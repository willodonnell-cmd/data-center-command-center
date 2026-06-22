"use client";

import Link from "next/link";
import { usePathname, useSearchParams } from "next/navigation";
import { useCallback, useEffect, useMemo, useState } from "react";

type SectionId = "external" | "internal" | "growth";
type ManualSectionId = SectionId | `manual-section:${string}` | "unassigned";

type AdminFields = {
  owner?: string;
  targetDate?: string;
  priority?: string;
  status?: string;
  notes?: string;
  solutionIdeas?: string;
  followUpQuestions?: string;
  relatedPeople?: string;
  relatedDocuments?: string;
};

type IssueContentFields = {
  title: string;
  description: string;
  discussed: string;
  openSpace: string;
};

type IssueTrackingFields = {
  trackingPerson?: string;
  trackingDate?: string;
  trackingOutcome?: string;
};

type EditableMetadata = {
  updatedAt?: string;
  editedBy?: string;
};

type IssueContentOverride = Partial<IssueContentFields & IssueTrackingFields> & {
  metadata?: Partial<Record<keyof IssueContentFields, EditableMetadata>>;
};

type AdminIssueEnrichment = AdminFields & {
  metadata?: Partial<Record<keyof AdminFields, EditableMetadata>>;
};

type Issue = {
  id: string;
  section: SectionId;
  title: string;
  description: string;
  discussed: string[];
  openSpace: string[];
};

type ManualIssue = {
  id: string;
  section?: Exclude<ManualSectionId, "unassigned">;
  title: string;
  description?: string;
  discussed?: string;
  openSpace?: string;
  adminNotes?: string;
  trackingPerson?: string;
  trackingDate?: string;
  trackingOutcome?: string;
  createdAt: string;
  updatedAt: string;
  editedBy?: string;
};

type ManualIssueFormFields = {
  title: string;
  section: ManualSectionId;
  description: string;
  discussed: string;
  openSpace: string;
  adminNotes: string;
  trackingPerson: string;
  trackingDate: string;
  trackingOutcome: string;
};

type ManualSection = {
  id: string;
  title: string;
  description?: string;
  createdAt: string;
  updatedAt: string;
};

type IssueSection = {
  id: SectionId;
  title: string;
  intro: string;
  issues: Issue[];
};

type Note = {
  id: string;
  text: string;
  tag?: string;
  linkedIssue?: string;
  followUp?: string;
  createdAt: string;
  updatedAt?: string;
  editedBy?: string;
};

type NvidiaDocumentVisibility = "context_only" | "library_plus_context";

type NvidiaContextItemType = "user_upload" | "jensen_output" | "advisor_output";

type NvidiaContextItem = {
  id: string;
  title: string;
  fileName: string;
  sharePointItemId: string;
  sharePointDriveId: string;
  sharePointUrl: string;
  libraryPath: string;
  uploadedBy: string;
  uploadedAt: string;
  sourceType: NvidiaContextItemType;
  visibility: NvidiaDocumentVisibility;
  mimeType: string;
  sizeBytes: number;
  status: string;
  tags?: string[];
  contextText?: string;
};

type NvidiaContextDraftItem = Omit<
  NvidiaContextItem,
  "sharePointItemId" | "sharePointDriveId" | "sharePointUrl" | "libraryPath" | "uploadedBy"
>;

type SearchResult = {
  id: string;
  title: string;
  section: string;
  href: string;
  excerpt: string;
  markedForFollowUp?: boolean;
  collectionNames?: string[];
};

type FollowUpEntry = {
  priority?: "high" | "medium" | "low";
  updatedAt: string;
};

type FollowUpState = Record<string, FollowUpEntry>;

type CollectionItemType = "issue" | "nvidia-note" | "note";

type Collection = {
  id: string;
  name: string;
  itemKeys: string[];
  createdAt: string;
  updatedAt: string;
};

type AdvisorMessage = {
  id: string;
  role: "user" | "assistant";
  content: string;
};

type NvidiaSectionNote = {
  text: string;
  updatedAt: string;
};

type NvidiaSectionNotes = Record<string, NvidiaSectionNote>;

type NvidiaEditableBox = {
  text: string;
  updatedAt: string;
};

type NvidiaEditableBoxes = Record<string, NvidiaEditableBox>;

type CollectionsState = Record<string, Collection>;

function identityState<T>(value: T) {
  return value;
}

const enrichmentStorageKey = "data-center-command-center-enrichment-v1";
const notesStorageKey = "data-center-command-center-notes-v1";
const followUpStorageKey = "data-center-command-center-follow-up-v1";
const collectionsStorageKey = "data-center-command-center-collections-v1";
const contentOverridesStorageKey = "data-center-command-center-content-overrides-v1";
const manualIssuesStorageKey = "data-center-command-center-manual-issues-v1";
const manualSectionsStorageKey = "data-center-command-center-manual-sections-v1";
const aiAdvisorStorageKey = "data-center-command-center-ai-advisor-v1";
const nvidiaSectionNotesStorageKey = "data-center-command-center-nvidia-section-notes-v1";
const nvidiaEditableBoxesStorageKey = "data-center-command-center-nvidia-editable-boxes-v1";
const nvidiaHiddenContextItemsStorageKey = "data-center-command-center-nvidia-hidden-context-items-v1";
const nvidiaContextOrderStorageKey = "data-center-command-center-nvidia-context-order-v1";
const nvidiaContextUpdatedEvent = "data-center-command-center-nvidia-context-updated";

const mcpSeededNvidiaContextItems: NvidiaContextItem[] = [
  {
    id: "01PQE7X2IZSQY6U4G3JVH3DWEUOZXY5PYL",
    title: "Seven Lenses",
    fileName: "Seven_Lenses.docx",
    sharePointItemId: "01PQE7X2IZSQY6U4G3JVH3DWEUOZXY5PYL",
    sharePointDriveId:
      "b!af0WGmksJUabovYvr3Njq9oBWZqt4UJAhuEHrdeSI2Nse-5Uqc6HQ6XRfPpd4XiD",
    sharePointUrl:
      "https://prologis.sharepoint.com/:w:/s/DataCenter/IQAZlDHqcNtNT7HYlHZvjr8LAT8G_4257zZ_Cj1lKLaduSU",
    libraryPath: "nvidia-strategy/Seven_Lenses.docx",
    uploadedBy: "Codex SharePoint connector",
    uploadedAt: "2026-06-22T18:22:00Z",
    sourceType: "user_upload",
    visibility: "library_plus_context",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    sizeBytes: 13190,
    status: "available",
    tags: ["seed", "NVIDIA Strategy", "AI Factory"],
    contextText:
      "Reference document for shaping the NVIDIA vision through multiple strategic lenses.",
  },
  {
    id: "01PQE7X2JPDAVFWB7KSBC35PUF5WENJA6A",
    title: "The Long Fuse 1",
    fileName: "The_Long_Fuse_1.docx",
    sharePointItemId: "01PQE7X2JPDAVFWB7KSBC35PUF5WENJA6A",
    sharePointDriveId:
      "b!af0WGmksJUabovYvr3Njq9oBWZqt4UJAhuEHrdeSI2Nse-5Uqc6HQ6XRfPpd4XiD",
    sharePointUrl:
      "https://prologis.sharepoint.com/:w:/s/DataCenter/IQAvGCpbB-qQRb6-he2I1IPAAUp8C2V_XBoNaeSpMrnyAMc",
    libraryPath: "nvidia-strategy/The_Long_Fuse_1.docx",
    uploadedBy: "Codex SharePoint connector",
    uploadedAt: "2026-06-22T18:19:00Z",
    sourceType: "user_upload",
    visibility: "library_plus_context",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    sizeBytes: 43728,
    status: "available",
    tags: ["seed", "NVIDIA Strategy", "AI Factory"],
    contextText:
      "Reference document for long-range strategic framing around AI infrastructure, demand formation, and platform timing.",
  },
  {
    id: "01PQE7X2JOH5YUFGZHY5GK3NHARICEXDF7",
    title: "Infrastructure for the Intelligent Economy v5",
    fileName: "Infrastructure_for_the_Intelligent_Economy_v5.docx",
    sharePointItemId: "01PQE7X2JOH5YUFGZHY5GK3NHARICEXDF7",
    sharePointDriveId:
      "b!af0WGmksJUabovYvr3Njq9oBWZqt4UJAhuEHrdeSI2Nse-5Uqc6HQ6XRfPpd4XiD",
    sharePointUrl:
      "https://prologis.sharepoint.com/:w:/s/DataCenter/IQAuP3FCmyfHTK204IoES4y_AV73xOApcKrLIh-jDd94IJ8",
    libraryPath: "nvidia-strategy/Infrastructure_for_the_Intelligent_Economy_v5.docx",
    uploadedBy: "Codex SharePoint connector",
    uploadedAt: "2026-06-22T18:12:54Z",
    sourceType: "user_upload",
    visibility: "library_plus_context",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    sizeBytes: 17964,
    status: "available",
    tags: ["seed", "NVIDIA Strategy", "AI Factory"],
    contextText:
      "Reference document for the NVIDIA AI factory thesis and the broader infrastructure-for-intelligence vision.",
  },
];

const issueSections: IssueSection[] = [
  {
    id: "external",
    title: "External Challenges",
    intro:
      "External constraints putting pressure on the original land-and-power strategy.",
    issues: [
      {
        id: "utilities",
        section: "external",
        title: "Utilities",
        description:
          "Utilities are missing or extending delivery timelines, and even previously reliable power positions may need more verification.",
        discussed: [
          "Delivery timelines slipping by months or years",
          "Advanced-stage power being pushed back",
          "Concern that secured power may still carry delivery risk",
          "Need for executive-level utility engagement in critical markets",
          "Examples discussed: Georgia Power, Dominion, Hoosier, Oncor, ComEd, Nevada Energy, PG&E",
        ],
        openSpace: [
          "What verification standard should be used before treating power as dependable?",
          "Where does executive-level utility engagement change outcomes?",
        ],
      },
      {
        id: "esas-power-preservation",
        section: "external",
        title: "ESAs / Power Preservation",
        description:
          "Utilities are requiring ESAs on compressed timelines that may not match customer leasing timelines.",
        discussed: [
          "ESA moves power from advanced stage to secured",
          "Utilities may require 90-day execution windows",
          "Leasing timelines can be longer than ESA timelines",
          "Customers can sign early because they are end users",
          "Prologis has historically brought customers into ESAs rather than signing directly",
          "Minimum demand charges increase risk",
        ],
        openSpace: [
          "Which preservation structures can work without Prologis retaining all ESA risk?",
          "Where do customer timing and utility timing need to be bridged?",
        ],
      },
      {
        id: "regulatory-ratepayer-backlash",
        section: "external",
        title: "Regulatory / Ratepayer Backlash",
        description:
          "Data center load is creating ratepayer, regulatory, and political backlash.",
        discussed: [
          "Utilities face pressure from ratepayers, shareholders, regulators, and communities",
          "Large-load rate structures are changing",
          "Minimum demand charges are becoming more important",
          "Data centers may be blamed for broader grid upgrades",
          "Some utilities argue data centers may actually lower rate cases over time",
        ],
        openSpace: [
          "How should Prologis explain the ratepayer impact of large-load projects?",
          "Which utility and regulatory positions need market-by-market tracking?",
        ],
      },
      {
        id: "municipalities-entitlements-community",
        section: "external",
        title: "Municipalities / Entitlements / Community Opposition",
        description:
          "Local entitlement and community opposition are becoming a major constraint.",
        discussed: [
          "Public hearings are increasingly difficult",
          "Moratoriums are spreading",
          "AI and data centers are polling poorly as categories",
          "North Virginia entitlement package was withdrawn",
          "Community meeting playbooks may need to become more systematic",
        ],
        openSpace: [
          "Which community playbooks are repeatable across markets?",
          "Where is local opposition changing the feasibility of the land-and-power strategy?",
        ],
      },
      {
        id: "hyperscaler-customer-dynamics",
        section: "external",
        title: "Hyperscaler / Customer Dynamics",
        description:
          "Hyperscalers may increasingly use third-party developers only for near-term power or bypass developers when timelines slip.",
        discussed: [
          "Customers have their own development arms",
          "Third-party demand may be concentrated inside near-term power windows",
          "Google pursued Roanoke after Prologis fell out of contract",
          "AWS, Google, Meta, Oracle, Microsoft, NVIDIA, NeoClouds, and frontier AI customers all have different risk profiles",
        ],
        openSpace: [
          "Which customer segments value Prologis differently?",
          "How should the strategy respond when customers can self-develop or bypass developers?",
        ],
      },
      {
        id: "supply-chain-design-complexity",
        section: "external",
        title: "Supply Chain / Design Complexity",
        description:
          "Data center supply chain strategy is harder than expected because customer designs, utility specs, and equipment assumptions vary.",
        discussed: [
          "Google, NVIDIA, AWS, and Meta may want different builds",
          "Generator strategies are changing",
          "Utility equipment can be utility-specific",
          "Phantom supply-chain orders may be clogging the market",
          "Bespoke design choices created issues in prior projects",
          "NVIDIA reference design could potentially simplify supply chain around DSX / AI factory architecture",
        ],
        openSpace: [
          "Where can Prologis standardize without constraining customer demand?",
          "Can NVIDIA reference design simplify equipment and execution risk?",
        ],
      },
    ],
  },
  {
    id: "internal",
    title: "Internal Prologis Capabilities",
    intro:
      "Internal capability, accountability, and execution gaps that may limit scale.",
    issues: [
      {
        id: "accountability-ownership",
        section: "internal",
        title: "Accountability / Ownership",
        description:
          "Key responsibilities may be owned by \"everyone and no one.\"",
        discussed: [
          "Need clarity on who owns land readiness",
          "Need clarity on who owns entitlement readiness",
          "Need clarity on who owns utility pathways, easements, DOT approvals, and PUC items",
          "Need project-level accountability from land acquisition through stabilization",
          "Finger-pointing between development, deployment, and development services was discussed",
        ],
        openSpace: [
          "What should project-level accountability cover from land acquisition through stabilization?",
          "Which responsibilities require a single accountable owner once the admin layer is built out?",
        ],
      },
      {
        id: "organizational-capability-model",
        section: "internal",
        title: "Organizational Capability Model",
        description:
          "Data centers may require a more specialized operating model than traditional logistics development.",
        discussed: [
          "Generalist development model may not be sufficient",
          "Dedicated development services, entitlement, pre-development, construction, and utility interface roles may be needed",
          "Team may need to rethink the organization from scratch",
          "Potential SWAT-team model was discussed",
        ],
        openSpace: [
          "Which capabilities should be dedicated rather than borrowed from the logistics model?",
          "What operating model would make the business scalable without overbuilding process too early?",
        ],
      },
      {
        id: "development-readiness",
        section: "internal",
        title: "Development Readiness",
        description:
          "Data center projects expose readiness gaps that may have been tolerable in logistics but are not tolerable here.",
        discussed: [
          "DOT approvals",
          "Easement pathways",
          "Utility pathways",
          "Lot-line adjustments",
          "PUC items",
          "Site readiness before capital partner contribution or sale",
        ],
        openSpace: [
          "What readiness checklist is needed before a project is contributed, sold, or marketed?",
          "Which readiness gaps create the highest schedule risk?",
        ],
      },
      {
        id: "entitlement-capability",
        section: "internal",
        title: "Entitlement Capability",
        description:
          "Entitlements require specialized resources, playbooks, systems, and local expertise.",
        discussed: [
          "Courtney Bell discussed as a scalable technical entitlement resource",
          "Buddy Reiser discussed as a potential hire with Loudoun County experience",
          "California playbook may be more advanced than other regions",
          "Need repeatable systems, processes, file trees, and checklists",
        ],
        openSpace: [
          "Which entitlement playbooks should become reusable systems?",
          "Where is local expertise required rather than general process?",
        ],
      },
      {
        id: "construction-execution",
        section: "internal",
        title: "Construction Execution",
        description:
          "Data center construction is a different execution challenge from traditional industrial development.",
        discussed: [
          "Construction sites may involve thousands of workers",
          "GC and subcontractor selection matter more",
          "Wrong partners caused cost and schedule overruns",
          "Bespoke solutions such as OptiStacks created execution risk",
          "Modularity and generic building blocks were discussed as important",
        ],
        openSpace: [
          "Which construction capabilities must be internal, partnered, or standardized?",
          "How can modularity reduce cost and schedule variance?",
        ],
      },
      {
        id: "commercial-customer-coverage",
        section: "internal",
        title: "Commercial / Customer Coverage",
        description:
          "The business may need a stronger commercial or revenue-owner mindset around hyperscaler and strategic customer relationships.",
        discussed: [
          "Need clarity on customer relationship ownership",
          "Need better understanding of what customers actually want",
          "Need dynamic messaging as the business evolves",
          "Hyperscaler relationships are central to the strategy",
        ],
        openSpace: [
          "Who should own strategic customer understanding over time?",
          "What messaging needs to change as the business model evolves?",
        ],
      },
      {
        id: "data-center-expertise-gap",
        section: "internal",
        title: "Data Center Expertise Gap",
        description:
          "The team discussed whether Prologis has enough people who live and breathe data centers the way Prologis understands logistics.",
        discussed: [
          "Data centers are becoming a specialized business",
          "Customer requirements, power architecture, latency, inference, training, and capital structures require deeper expertise",
          "External advisors or experts may be useful later",
        ],
        openSpace: [
          "Which expertise gaps are most important to fill first?",
          "Where should external advice supplement internal capability?",
        ],
      },
    ],
  },
  {
    id: "growth",
    title: "Growth / Strategic Model Opportunities",
    intro: "Possible growth paths and strategic model changes.",
    issues: [
      {
        id: "nvidia-partnership",
        section: "growth",
        title: "NVIDIA Partnership",
        description:
          "NVIDIA may be a strategic partner that helps reshape the business model, but the structure is unresolved.",
        discussed: [
          "NVIDIA may want Prologis to build its reference design / AI factories",
          "Possible large \"headstock\" investment was discussed",
          "NVIDIA could potentially help with ESAs",
          "NVIDIA could help standardize supply chain around DSX / AI factory architecture",
          "Need to avoid unnecessary exclusivity that alienates hyperscalers",
          "Need clarity on lease support, vacancy bridges, partial guarantees, and ecosystem demand",
        ],
        openSpace: [
          "What exactly does NVIDIA want from Prologis, and what does Prologis want in return?",
          "Which support mechanisms are real enough to underwrite?",
        ],
      },
      {
        id: "capital-formation-esa-risk-sharing",
        section: "growth",
        title: "Capital Formation / ESA Risk Sharing",
        description:
          "The group discussed whether third-party capital, customers, NVIDIA, or another structure can help preserve power without Prologis retaining all ESA risk.",
        discussed: [
          "Potential third-party capital model for ESAs",
          "Quantum implications",
          "Blue Owl reaction to NVIDIA gigawatt campus",
          "Prologis may need to rethink capital structure if NVIDIA model becomes real",
          "Question of how much land lift / powered-land lift Prologis gives up to reduce risk",
        ],
        openSpace: [
          "What capital structures could bridge ESA timing mismatch?",
          "How much upside should Prologis trade away to reduce power-preservation risk?",
        ],
      },
      {
        id: "power-energy-infrastructure",
        section: "growth",
        title: "Power / Energy Infrastructure",
        description:
          "Prologis may need to move beyond the dual-fed utility model over time.",
        discussed: [
          "Need to understand on-prem power options",
          "Need prototype designs for logistics and data center power solutions",
          "Need capability in large on-prem plants for durable data center strategy",
          "Crusoe comparison was discussed",
          "SMRs may matter long term but are not near-term solutions in dense urban markets",
        ],
        openSpace: [
          "Which power solutions are near-term practical versus long-term strategic?",
          "Where does power capability become a core part of the business model?",
        ],
      },
      {
        id: "infill-edge-data-centers",
        section: "growth",
        title: "Infill Edge Data Centers",
        description:
          "Certain highly fungible infill edge data centers may be crown-jewel assets worth owning differently.",
        discussed: [
          "Potentially 100 MW and below",
          "Relevant markets discussed: Silicon Valley, Northern Virginia, Paris, London, Amsterdam, Dallas, Atlanta",
          "Could serve hyperscalers, NeoClouds, colocation providers, or smaller users",
          "Obsolescence risk still needs to be understood",
          "Ultra-low-latency inference thesis is uncertain",
        ],
        openSpace: [
          "Which infill sites are scarce enough to own differently?",
          "What would make the ultra-low-latency inference thesis wrong?",
        ],
      },
      {
        id: "neocloud-strategy",
        section: "growth",
        title: "NeoCloud Strategy",
        description:
          "NeoClouds may provide demand, especially where investment-grade customers are not interested, but credit and structure matter.",
        discussed: [
          "CoreWeave, Lambda Labs, Fluidstack discussed",
          "Lehigh Valley example discussed",
          "Potentially attractive economics but weaker credit",
          "Need to understand guarantees, wraps, backstops, and capital partner appetite",
        ],
        openSpace: [
          "Which NeoCloud structures are financeable?",
          "Where can weaker credit be wrapped, guaranteed, or shared with third-party capital?",
        ],
      },
      {
        id: "frontier-ai-customers",
        section: "growth",
        title: "Frontier AI Customers",
        description:
          "Frontier AI customers such as Anthropic and OpenAI may create high-return opportunities before they become investment grade.",
        discussed: [
          "Anthropic discussed as potentially willing to pay higher returns",
          "Credit risk remains important",
          "Risk may be shared with third-party capital",
          "Opportunity may compress if customers become investment grade",
        ],
        openSpace: [
          "Which frontier AI opportunities justify taking earlier credit risk?",
          "How quickly does the opportunity compress as customers mature?",
        ],
      },
      {
        id: "business-plan-refresh",
        section: "growth",
        title: "Business Plan Refresh",
        description:
          "The group discussed using GPT and Codex-style tools to refresh the data center business plan and create a more dynamic operating view.",
        discussed: [
          "Prior business plan may need to be refreshed",
          "Five-year outlook versus broader pipeline view was discussed",
          "Dynamic messaging is needed as the business evolves",
          "Red team / green team concept was mentioned, but do not build a large advisor module yet",
        ],
        openSpace: [
          "What should the refreshed business plan clarify first?",
          "How can the operating view stay dynamic without becoming a large workflow system?",
        ],
      },
    ],
  },
];

const allIssues = issueSections.flatMap((section) => section.issues);

const nvidiaStrategicIssueGroups = [
  {
    title: "AI Factory",
    issues: [
      "Which workloads justify capacity now, and which are generic compute in a supply-chain costume?",
      "Has NVIDIA committed something scarce, or just signaled?",
      "What is the minimum support package that makes a campus underwritable without us sponsoring speculative capacity?",
      "Which one control point do we protect: powered land, customer aggregation, operations, execution, or the intelligence layer? Not all five.",
    ],
  },
  {
    title: "Simulation Engine",
    issues: [
      "What is the first workflow we win, and what metric proves it?",
      "Can past RFPs build a useful schema before we depend on live WMS, labor, or sensor data we do not have rights to?",
      "Design twin to operating twin: is the gate data rights or model fidelity?",
      "Own the stack, or stay neutral and translate between everyone's tools? They pull opposite ways. This is the decision the page hangs on.",
    ],
  },
] as const;

const nvidiaPageNavItems = [
  ["Thesis", "nvidia-thesis"],
  ["Right to Play", "nvidia-right-to-play"],
  ["Partnership", "nvidia-partnership"],
  ["AI Factory", "nvidia-ai-factory"],
  ["Simulation", "nvidia-simulation"],
  ["Questions", "nvidia-questions"],
  ["Library", "nvidia-library"],
  ["Notes", "nvidia-notes"],
] as const;

const navItems = [
  ["Issue Map", "/"],
  ["NVIDIA Strategy", "/nvidia-strategy"],
  ["Notes", "/notes"],
  ["Admin", "/admin"],
] as const;

const enrichmentLabels: Array<[keyof AdminFields, string, "input" | "textarea"]> = [
  ["owner", "Owner", "input"],
  ["targetDate", "Target date", "input"],
  ["priority", "Priority", "input"],
  ["status", "Status", "input"],
  ["notes", "Notes", "textarea"],
  ["solutionIdeas", "Solution ideas", "textarea"],
  ["followUpQuestions", "Follow-up questions", "textarea"],
  ["relatedPeople", "Related people", "textarea"],
  ["relatedDocuments", "Related documents", "textarea"],
];

const alwaysVisibleAdminFields: Array<keyof AdminFields> = ["notes"];

const optionalAdminFields = enrichmentLabels.filter(
  ([field]) => !alwaysVisibleAdminFields.includes(field),
);

const contentFieldLabels: Array<[keyof IssueContentFields, string, "input" | "textarea"]> = [
  ["title", "Issue name", "input"],
  ["description", "Short description", "textarea"],
  ["discussed", "What was discussed", "textarea"],
  ["openSpace", "Open questions / solution space", "textarea"],
];

const trackingFieldLabels: Array<
  [keyof IssueTrackingFields, string, "input" | "date" | "textarea"]
> = [
  ["trackingPerson", "Person", "input"],
  ["trackingDate", "Date", "date"],
  ["trackingOutcome", "Outcome", "textarea"],
];

const manualIssueSectionOptions: Array<[ManualSectionId, string]> = [
  ["unassigned", "Unassigned"],
  ["external", "External Challenges"],
  ["internal", "Internal Prologis Capabilities"],
  ["growth", "Growth / Strategic Model Opportunities"],
];

function getManualSectionKey(section: ManualSection) {
  return `manual-section:${section.id}` as const;
}

function getManualSectionAnchorId(section: ManualSection) {
  return `section-${section.id}`;
}

function compactManualSection(section: ManualSection) {
  return {
    id: section.id,
    title: section.title.trim(),
    createdAt: section.createdAt,
    updatedAt: section.updatedAt,
    ...(section.description?.trim()
      ? { description: section.description.trim() }
      : {}),
  } as ManualSection;
}

function compactManualSections(manualSections: ManualSection[]) {
  return manualSections
    .filter((section) => section.title.trim())
    .map(compactManualSection)
    .sort((first, second) => {
      const firstTime = Date.parse(first.createdAt);
      const secondTime = Date.parse(second.createdAt);
      if (Number.isNaN(firstTime) || Number.isNaN(secondTime)) {
        return first.title.localeCompare(second.title);
      }
      return firstTime - secondTime;
    });
}

function getManualIssueSectionOptions(
  manualSections: ManualSection[],
): Array<[ManualSectionId, string]> {
  return [
    ...manualIssueSectionOptions,
    ...compactManualSections(manualSections).map(
      (section) => [getManualSectionKey(section), section.title] as const,
    ),
  ];
}

function orderedCollections(collections: CollectionsState) {
  return Object.values(collections).sort((first, second) => {
    const firstTime = Date.parse(first.createdAt);
    const secondTime = Date.parse(second.createdAt);

    if (Number.isNaN(firstTime) || Number.isNaN(secondTime)) {
      return first.name.localeCompare(second.name);
    }

    return firstTime - secondTime;
  });
}

function compactManualIssue(issue: ManualIssue) {
  const compacted: ManualIssue = {
    id: issue.id,
    title: issue.title.trim(),
    createdAt: issue.createdAt,
    updatedAt: issue.updatedAt,
    ...(issue.section ? { section: issue.section } : {}),
    ...(issue.editedBy?.trim() ? { editedBy: issue.editedBy.trim() } : {}),
    ...(issue.description?.trim() ? { description: issue.description.trim() } : {}),
    ...(issue.discussed?.trim() ? { discussed: issue.discussed.trim() } : {}),
    ...(issue.openSpace?.trim() ? { openSpace: issue.openSpace.trim() } : {}),
    ...(issue.adminNotes?.trim() ? { adminNotes: issue.adminNotes.trim() } : {}),
    ...(issue.trackingPerson?.trim() ? { trackingPerson: issue.trackingPerson.trim() } : {}),
    ...(issue.trackingDate?.trim() ? { trackingDate: issue.trackingDate.trim() } : {}),
    ...(issue.trackingOutcome?.trim() ? { trackingOutcome: issue.trackingOutcome.trim() } : {}),
  };

  return compacted;
}

function compactManualIssues(manualIssues: ManualIssue[]) {
  return manualIssues
    .filter((issue) => issue.title.trim())
    .map(compactManualIssue)
    .sort((first, second) => {
      const firstTime = Date.parse(first.createdAt);
      const secondTime = Date.parse(second.createdAt);
      if (Number.isNaN(firstTime) || Number.isNaN(secondTime)) {
        return first.title.localeCompare(second.title);
      }
      return firstTime - secondTime;
    });
}

function getManualIssuesForSection(
  manualIssues: ManualIssue[],
  sectionId: ManualSectionId,
) {
  const compacted = compactManualIssues(manualIssues);
  return compacted.filter((issue) =>
    sectionId === "unassigned"
      ? !issue.section
      : issue.section === sectionId,
  );
}

function getManualIssueAnchorId(issue: ManualIssue) {
  return `manual-${issue.id}`;
}

function getManualIssueFollowUpKey(issue: ManualIssue) {
  return `manual-issue:${issue.id}`;
}

function getManualIssueCollectionKey(issue: ManualIssue) {
  return `manual-issue:${issue.id}`;
}

function getDisplayedManualIssueContent(issue: ManualIssue) {
  return {
    title: issue.title,
    description: issue.description ?? "",
    discussed: splitContentList(issue.discussed ?? ""),
    openSpace: splitContentList(issue.openSpace ?? ""),
  };
}

function getVisibleTrackingFields(fields?: IssueTrackingFields) {
  if (!fields) return [];
  return trackingFieldLabels
    .map(([field, label]) => [label, fields[field] ?? ""] as const)
    .filter(([, value]) => value.trim());
}

function compactContentOverride(fields: IssueContentOverride) {
  const compactedFields = Object.fromEntries(
    contentFieldLabels
      .map(([field]) => [field, fields[field]] as const)
      .filter(([, value]) => value?.trim())
      .map(([field, value]) => [field, value?.trim()] as const),
  ) as Partial<IssueContentFields>;
  const trackingFields = Object.fromEntries(
    trackingFieldLabels
      .map(([field]) => [field, fields[field]] as const)
      .filter(([, value]) => value?.trim())
      .map(([field, value]) => [field, value?.trim()] as const),
  ) as IssueTrackingFields;
  const metadata = Object.fromEntries(
    Object.entries(fields.metadata ?? {}).filter(
      ([field]) => compactedFields[field as keyof IssueContentFields],
    ),
  ) as IssueContentOverride["metadata"];

  return {
    ...compactedFields,
    ...trackingFields,
    ...(metadata && Object.keys(metadata).length ? { metadata } : {}),
  } as IssueContentOverride;
}

function compactContentOverrides(overrides: Record<string, IssueContentOverride>) {
  return Object.fromEntries(
    Object.entries(overrides)
      .map(([issueId, fields]) => [issueId, compactContentOverride(fields)] as const)
      .filter(([, fields]) =>
        contentFieldLabels.some(([field]) => fields[field]?.trim()) ||
        trackingFieldLabels.some(([field]) => fields[field]?.trim()),
      ),
  ) as Record<string, IssueContentOverride>;
}

function compactAdminFields(fields: AdminIssueEnrichment) {
  const compactedFields = Object.fromEntries(
    enrichmentLabels
      .map(([field]) => [field, fields[field]] as const)
      .filter(([, value]) => value?.trim()),
  ) as AdminFields;
  const metadata = Object.fromEntries(
    Object.entries(fields.metadata ?? {}).filter(
      ([field]) => compactedFields[field as keyof AdminFields],
    ),
  ) as AdminIssueEnrichment["metadata"];

  return {
    ...compactedFields,
    ...(metadata && Object.keys(metadata).length ? { metadata } : {}),
  } as AdminIssueEnrichment;
}

function compactEnrichment(enrichment: Record<string, AdminIssueEnrichment>) {
  return Object.fromEntries(
    Object.entries(enrichment)
      .map(([issueId, fields]) => [issueId, compactAdminFields(fields)] as const)
      .filter(([, fields]) =>
        enrichmentLabels.some(([field]) => fields[field]?.trim()),
      ),
  ) as Record<string, AdminIssueEnrichment>;
}

function getSeededIssueContent(issue: Issue): IssueContentFields {
  return {
    title: issue.title,
    description: issue.description,
    discussed: issue.discussed.join("\n"),
    openSpace: issue.openSpace.join("\n"),
  };
}

function splitContentList(value: string) {
  return value
    .split("\n")
    .map((item) => item.trim())
    .filter(Boolean);
}

function getDisplayedIssueContent(
  issue: Issue,
  override?: IssueContentOverride,
) {
  const seeded = getSeededIssueContent(issue);
  const compactedOverride = override ? compactContentOverride(override) : {};

  return {
    title: compactedOverride.title ?? seeded.title,
    description: compactedOverride.description ?? seeded.description,
    discussed: splitContentList(compactedOverride.discussed ?? seeded.discussed),
    openSpace: splitContentList(compactedOverride.openSpace ?? seeded.openSpace),
  };
}

function getEditedContentLabels(contentOverride?: IssueContentOverride) {
  const compactedOverride = contentOverride
    ? compactContentOverride(contentOverride)
    : {};
  return contentFieldLabels
    .filter(([field]) => compactedOverride[field]?.trim())
    .map(([, label]) => label);
}

function formatLastEdited(
  metadata?: EditableMetadata,
  fallbackDate?: string,
) {
  const date = metadata?.updatedAt ?? fallbackDate;
  if (!date) return "";

  const formattedDate = formatTimestamp(date);

  return metadata?.editedBy
    ? `Last edited by ${metadata.editedBy}, ${formattedDate}`
    : `Last edited ${formattedDate}`;
}

function formatTimestamp(timestamp: string) {
  const parsedDate = new Date(timestamp);
  return Number.isNaN(parsedDate.getTime())
    ? timestamp
    : new Intl.DateTimeFormat("en-US", {
        year: "numeric",
        month: "short",
        day: "numeric",
        hour: "numeric",
        minute: "2-digit",
        timeZone: "UTC",
      }).format(parsedDate);
}

function formatFileSize(size: number) {
  if (size < 1024) return `${size} B`;
  if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
  return `${(size / (1024 * 1024)).toFixed(1)} MB`;
}

function getIssueAnchorId(issue: Issue) {
  return issue.id;
}

function getNoteAnchorId(note: Note) {
  return `note-${note.id}`;
}

function getNvidiaContextAnchorId(item: NvidiaContextItem) {
  return `nvidia-context-${item.id}`;
}

function getIssueFollowUpKey(issue: Issue) {
  return `issue:${issue.id}`;
}

function getNoteFollowUpKey(note: Note) {
  return note.tag === "NVIDIA Strategy"
    ? `nvidia-note:${note.id}`
    : `note:${note.id}`;
}

function getIssueCollectionKey(issue: Issue) {
  return `issue:${issue.id}`;
}

function getNoteCollectionKey(note: Note) {
  return note.tag === "NVIDIA Strategy"
    ? `nvidia-note:${note.id}`
    : `note:${note.id}`;
}

function getCollectionItemDescriptor(
  itemKey: string,
  notes: Note[],
  contentOverrides: Record<string, IssueContentOverride> = {},
  manualIssues: ManualIssue[] = [],
  manualSections: ManualSection[] = [],
) {
  if (itemKey.startsWith("manual-issue:")) {
    const issueId = itemKey.replace("manual-issue:", "");
    const issue = compactManualIssues(manualIssues).find(
      (candidate) => candidate.id === issueId,
    );
    return issue
      ? {
          type: "issue" as const,
          title: issue.title,
          section: issue.section
            ? issueSections.find((section) => section.id === issue.section)?.title ??
              compactManualSections(manualSections).find(
                (section) => getManualSectionKey(section) === issue.section,
              )?.title ??
              "Issue Map"
            : "Unassigned",
          href: `/issue-map#${getManualIssueAnchorId(issue)}`,
        }
      : null;
  }

  if (itemKey.startsWith("issue:")) {
    const issueId = itemKey.replace("issue:", "");
    const issue = allIssues.find((candidate) => candidate.id === issueId);
    const displayContent = issue
      ? getDisplayedIssueContent(issue, contentOverrides[issue.id])
      : null;
    return issue
      ? {
          type: "issue" as const,
          title: displayContent?.title ?? issue.title,
          section: "Issue Map",
          href: `/issue-map#${getIssueAnchorId(issue)}`,
        }
      : null;
  }

  const isNvidia = itemKey.startsWith("nvidia-note:");
  const noteId = itemKey.replace("nvidia-note:", "").replace("note:", "");
  const note = notes.find((candidate) => candidate.id === noteId);
  if (!note) return null;

  return {
    type: (isNvidia ? "nvidia-note" : "note") as CollectionItemType,
    title: isNvidia ? "NVIDIA Strategy note" : "Note",
    section: isNvidia ? "NVIDIA Strategy" : "Notes",
    href: isNvidia
      ? `/nvidia-strategy#${getNoteAnchorId(note)}`
      : `/notes#${getNoteAnchorId(note)}`,
  };
}

function usePresentationState() {
  const searchParams = useSearchParams();
  const mode = searchParams.get("present");
  const collectionId = searchParams.get("collection") ?? undefined;

  if (mode === "collection" && collectionId) {
    return { mode: "collection", collectionId } as const;
  }

  if (mode === "issue-map") {
    return { mode: "issue-map" } as const;
  }

  return null;
}

function buildSearchResults(
  query: string,
  enrichment: Record<string, AdminIssueEnrichment>,
  notes: Note[],
  followUp: FollowUpState,
  collections: CollectionsState,
  contentOverrides: Record<string, IssueContentOverride>,
  manualIssues: ManualIssue[],
  manualSections: ManualSection[],
  nvidiaContextItems: NvidiaContextItem[] = [],
) {
  const normalizedQuery = query.trim().toLowerCase();
  if (!normalizedQuery) return [];

  const compactedEnrichment = compactEnrichment(enrichment);
  const compactedContentOverrides = compactContentOverrides(contentOverrides);
  const results: SearchResult[] = [];
  const collectionList = orderedCollections(collections);

  collectionList.forEach((collection) => {
    if (!collection.name.toLowerCase().includes(normalizedQuery)) return;
    results.push({
      id: `collection-${collection.id}`,
      title: collection.name,
      section: "Collections",
      href: `/notes#collection-${collection.id}`,
      excerpt: `${collection.itemKeys.length} item${collection.itemKeys.length === 1 ? "" : "s"}`,
    });
  });

  issueSections.forEach((section) => {
    section.issues.forEach((issue) => {
      const issueEnrichment = compactedEnrichment[issue.id] ?? {};
      const displayContent = getDisplayedIssueContent(
        issue,
        compactedContentOverrides[issue.id],
      );
      const seededContent = getSeededIssueContent(issue);
      const adminFields = enrichmentLabels
        .map(([field]) => {
          const value = issueEnrichment[field];
          return value ? `${labelForAdminField(field)}: ${value}` : "";
        })
        .filter((value) => value.trim());
      const searchableParts = [
        displayContent.title,
        displayContent.description,
        ...displayContent.discussed,
        ...displayContent.openSpace,
        seededContent.title,
        seededContent.description,
        seededContent.discussed,
        seededContent.openSpace,
        ...adminFields,
        compactedContentOverrides[issue.id]?.trackingPerson ?? "",
        compactedContentOverrides[issue.id]?.trackingDate ?? "",
        compactedContentOverrides[issue.id]?.trackingOutcome ?? "",
      ];
      const matchingPart = searchableParts.find((part) =>
        part.toLowerCase().includes(normalizedQuery),
      );

      if (matchingPart) {
        results.push({
          id: `issue-${issue.id}`,
          title: displayContent.title,
          section: section.title,
          href: `/issue-map#${getIssueAnchorId(issue)}`,
          excerpt: createSearchExcerpt(matchingPart, query),
          markedForFollowUp: Boolean(followUp[getIssueFollowUpKey(issue)]?.priority),
          collectionNames: collectionList
            .filter((collection) => collection.itemKeys.includes(getIssueCollectionKey(issue)))
            .map((collection) => collection.name),
        });
      }
    });
  });

  compactManualSections(manualSections).forEach((section) => {
    const searchableParts = [section.title, section.description ?? ""].filter((part) =>
      part.trim(),
    );
    const matchingPart = searchableParts.find((part) =>
      part.toLowerCase().includes(normalizedQuery),
    );

    if (matchingPart) {
      results.push({
        id: `manual-section-${section.id}`,
        title: section.title,
        section: "Custom section",
        href: `/issue-map#${getManualSectionAnchorId(section)}`,
        excerpt: createSearchExcerpt(matchingPart, query),
      });
    }
  });

  compactManualIssues(manualIssues).forEach((issue) => {
    const displayContent = getDisplayedManualIssueContent(issue);
    const manualSection = compactManualSections(manualSections).find(
      (section) => getManualSectionKey(section) === issue.section,
    );
    const sectionLabel = issue.section
      ? issueSections.find((section) => section.id === issue.section)?.title ??
        (manualSection ? `${manualSection.title} · Custom section` : undefined) ??
        "Issue Map"
      : "Unassigned";
    const searchableParts = [
      displayContent.title,
      displayContent.description,
      ...displayContent.discussed,
      ...displayContent.openSpace,
      issue.adminNotes ?? "",
      issue.trackingPerson ?? "",
      issue.trackingDate ?? "",
      issue.trackingOutcome ?? "",
    ].filter((part) => part.trim());
    const matchingPart = searchableParts.find((part) =>
      part.toLowerCase().includes(normalizedQuery),
    );

    if (matchingPart) {
      results.push({
        id: `manual-issue-${issue.id}`,
        title: displayContent.title,
        section: sectionLabel,
        href: `/issue-map#${getManualIssueAnchorId(issue)}`,
        excerpt: createSearchExcerpt(matchingPart, query),
        markedForFollowUp: Boolean(followUp[getManualIssueFollowUpKey(issue)]?.priority),
        collectionNames: collectionList
          .filter((collection) =>
            collection.itemKeys.includes(getManualIssueCollectionKey(issue)),
          )
          .map((collection) => collection.name),
      });
    }
  });

  notes.forEach((note) => {
    if (!note.text.toLowerCase().includes(normalizedQuery)) return;
    const isNvidia = note.tag === "NVIDIA Strategy";
    results.push({
      id: `note-${note.id}`,
      title: isNvidia ? "NVIDIA Strategy note" : "Note",
      section: isNvidia ? "NVIDIA Strategy" : "Notes",
      href: isNvidia
        ? `/nvidia-strategy#${getNoteAnchorId(note)}`
        : `/notes#${getNoteAnchorId(note)}`,
      excerpt: createSearchExcerpt(note.text, query),
      markedForFollowUp: Boolean(followUp[getNoteFollowUpKey(note)]?.priority),
      collectionNames: collectionList
        .filter((collection) => collection.itemKeys.includes(getNoteCollectionKey(note)))
        .map((collection) => collection.name),
    });
  });

  nvidiaContextItems.forEach((item) => {
    const searchableParts = [
      item.title,
      item.fileName ?? "",
      item.contextText ?? "",
      item.sourceType ?? "",
      item.sharePointUrl ?? "",
    ].filter((part) => part.trim());
    const matchingPart = searchableParts.find((part) =>
      part.toLowerCase().includes(normalizedQuery),
    );

    if (matchingPart) {
      results.push({
        id: `nvidia-context-${item.id}`,
        title: item.title,
        section:
          item.visibility === "library_plus_context"
            ? "NVIDIA Library + Context"
            : "NVIDIA Context",
        href: `/nvidia-strategy#${getNvidiaContextAnchorId(item)}`,
        excerpt: createSearchExcerpt(matchingPart, query),
      });
    }
  });

  return results;
}

function createSearchExcerpt(text: string, query: string) {
  const trimmedText = text.trim();
  const normalizedText = trimmedText.toLowerCase();
  const normalizedQuery = query.trim().toLowerCase();
  const matchIndex = normalizedText.indexOf(normalizedQuery);

  if (matchIndex < 0) return trimmedText.slice(0, 140);

  const start = Math.max(0, matchIndex - 48);
  const end = Math.min(trimmedText.length, matchIndex + normalizedQuery.length + 72);
  const prefix = start > 0 ? "... " : "";
  const suffix = end < trimmedText.length ? " ..." : "";

  return `${prefix}${trimmedText.slice(start, end)}${suffix}`;
}

function readLocalJsonState<T>(storageKey: string, fallback: T) {
  if (typeof window === "undefined") return fallback;
  try {
    const stored = localStorage.getItem(storageKey);
    return stored ? (JSON.parse(stored) as T) : fallback;
  } catch {
    return fallback;
  }
}

function useSharedJsonState<T>(
  storageKey: string,
  fallback: T,
  compactValue: (value: T) => T = identityState,
) {
  const [state, setState] = useState<T>(() => readLocalJsonState(storageKey, fallback));
  const [sharedLoaded, setSharedLoaded] = useState(false);

  useEffect(() => {
    let active = true;

    async function loadSharedState() {
      try {
        const response = await fetch(
          `/api/shared-state?key=${encodeURIComponent(storageKey)}`,
        );
        const data = (await response.json()) as { value?: T | null };
        if (!active) return;
        if (response.ok && data.value !== null && data.value !== undefined) {
          setState(data.value);
        }
      } finally {
        if (active) setSharedLoaded(true);
      }
    }

    loadSharedState();
    return () => {
      active = false;
    };
  }, [storageKey]);

  useEffect(() => {
    const compacted = compactValue(state);
    localStorage.setItem(storageKey, JSON.stringify(compacted));
    if (!sharedLoaded) return;

    const saveSharedState = window.setTimeout(() => {
      fetch("/api/shared-state", {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ key: storageKey, value: compacted }),
      }).catch(() => {
        // Local state remains available if shared persistence is not configured.
      });
    }, 250);

    return () => window.clearTimeout(saveSharedState);
  }, [compactValue, sharedLoaded, state, storageKey]);

  return [state, setState] as const;
}

function useEnrichment() {
  const [enrichment, setEnrichment] = useSharedJsonState<
    Record<string, AdminIssueEnrichment>
  >(enrichmentStorageKey, {}, compactEnrichment);

  return [enrichment, setEnrichment] as const;
}

function useContentOverrides() {
  const [contentOverrides, setContentOverrides] = useSharedJsonState<
    Record<string, IssueContentOverride>
  >(contentOverridesStorageKey, {}, compactContentOverrides);

  return [contentOverrides, setContentOverrides] as const;
}

function useManualIssues() {
  const [manualIssues, setManualIssues] = useSharedJsonState<ManualIssue[]>(
    manualIssuesStorageKey,
    [],
    compactManualIssues,
  );

  return [manualIssues, setManualIssues] as const;
}

function useManualSections() {
  const [manualSections, setManualSections] = useSharedJsonState<ManualSection[]>(
    manualSectionsStorageKey,
    [],
    compactManualSections,
  );

  return [manualSections, setManualSections] as const;
}

function useNotes() {
  const [notes, setNotes] = useSharedJsonState<Note[]>(notesStorageKey, []);

  return [notes, setNotes] as const;
}

function useNvidiaSectionNotes() {
  const [sectionNotes, setSectionNotes] = useSharedJsonState<NvidiaSectionNotes>(
    nvidiaSectionNotesStorageKey,
    {},
  );

  function updateSectionNote(sectionId: string, text: string) {
    setSectionNotes((current) => {
      const trimmed = text.trim();
      if (!trimmed) {
        const next = { ...current };
        delete next[sectionId];
        return next;
      }
      return {
        ...current,
        [sectionId]: {
          text,
          updatedAt: new Date().toISOString(),
        },
      };
    });
  }

  return [sectionNotes, updateSectionNote] as const;
}

function useNvidiaEditableBoxes() {
  const [boxEdits, setBoxEdits] = useSharedJsonState<NvidiaEditableBoxes>(
    nvidiaEditableBoxesStorageKey,
    {},
  );

  function saveBoxEdit(boxId: string, text: string) {
    setBoxEdits((current) => {
      const trimmed = text.trim();
      const next = { ...current };
      if (!trimmed) {
        delete next[boxId];
        return next;
      }
      next[boxId] = {
        text,
        updatedAt: new Date().toISOString(),
      };
      return next;
    });
  }

  return [boxEdits, saveBoxEdit] as const;
}

function isNvidiaContextItem(item: unknown): item is NvidiaContextItem {
  if (!item || typeof item !== "object") return false;
  const candidate = item as Partial<NvidiaContextItem>;
  return (
    typeof candidate.id === "string" &&
    typeof candidate.title === "string" &&
    typeof candidate.fileName === "string" &&
    typeof candidate.sharePointItemId === "string" &&
    typeof candidate.sharePointDriveId === "string" &&
    typeof candidate.sharePointUrl === "string" &&
    typeof candidate.libraryPath === "string" &&
    (candidate.sourceType === "user_upload" ||
      candidate.sourceType === "jensen_output" ||
      candidate.sourceType === "advisor_output") &&
    (candidate.visibility === "context_only" ||
      candidate.visibility === "library_plus_context")
  );
}

function mergeNvidiaContextItems(
  primaryItems: NvidiaContextItem[],
  fallbackItems: NvidiaContextItem[],
) {
  const primaryIds = new Set(primaryItems.map((item) => item.id));
  const primaryFileNames = new Set(
    primaryItems.map((item) => item.fileName.toLowerCase()),
  );

  return [
    ...primaryItems,
    ...fallbackItems.filter(
      (item) =>
        !primaryIds.has(item.id) &&
        !primaryFileNames.has(item.fileName.toLowerCase()),
    ),
  ];
}

function sortNvidiaContextItemsByOrder(
  items: NvidiaContextItem[],
  orderedItemIds: string[],
) {
  if (!orderedItemIds.length) return items;

  const orderById = new Map(orderedItemIds.map((itemId, index) => [itemId, index]));
  return [...items].sort((firstItem, secondItem) => {
    const firstOrder = orderById.get(firstItem.id);
    const secondOrder = orderById.get(secondItem.id);

    if (firstOrder === undefined && secondOrder === undefined) return 0;
    if (firstOrder === undefined) return 1;
    if (secondOrder === undefined) return -1;
    return firstOrder - secondOrder;
  });
}

function useNvidiaContextLibrary() {
  const [items, setItems] = useState<NvidiaContextItem[]>(mcpSeededNvidiaContextItems);
  const [hiddenItemIds, setHiddenItemIds] = useSharedJsonState<string[]>(
    nvidiaHiddenContextItemsStorageKey,
    [],
  );
  const [orderedItemIds, setOrderedItemIds] = useSharedJsonState<string[]>(
    nvidiaContextOrderStorageKey,
    [],
  );
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState("");

  const refreshItems = useCallback(async ({ quietConfigError = false } = {}) => {
    setLoading(true);
    setError("");

    try {
      const response = await fetch("/api/sharepoint/documents");
      const data = (await response.json()) as {
        documents?: unknown[];
        error?: string;
      };

      if (!response.ok) {
        throw new Error(data.error || "Could not load SharePoint documents.");
      }

      const serverItems = (data.documents ?? []).filter(isNvidiaContextItem);
      setItems((current) =>
        sortNvidiaContextItemsByOrder(
          mergeNvidiaContextItems(
            mergeNvidiaContextItems(serverItems, mcpSeededNvidiaContextItems),
            current,
          ).filter((item) => !hiddenItemIds.includes(item.id)),
          orderedItemIds,
        ),
      );
    } catch (loadError) {
      const message =
        loadError instanceof Error
          ? loadError.message
          : "Could not load SharePoint documents.";
      const isMissingRuntimeConfig = message.includes("SHAREPOINT_");
      setError(quietConfigError && isMissingRuntimeConfig ? "" : message);
    } finally {
      setLoading(false);
    }
  }, [hiddenItemIds, orderedItemIds]);

  useEffect(() => {
    const loadItems = window.setTimeout(() => {
      refreshItems({ quietConfigError: true });
    }, 0);

    return () => window.clearTimeout(loadItems);
  }, [refreshItems]);

  useEffect(() => {
    const syncSeededItems = window.setTimeout(() => {
      setItems((current) =>
        sortNvidiaContextItemsByOrder(
          mergeNvidiaContextItems(mcpSeededNvidiaContextItems, current).filter(
            (item) => !hiddenItemIds.includes(item.id),
          ),
          orderedItemIds,
        ),
      );
    }, 0);

    return () => window.clearTimeout(syncSeededItems);
  }, [hiddenItemIds, orderedItemIds]);

  useEffect(() => {
    function syncContextItem(event: Event) {
      const item = (event as CustomEvent<NvidiaContextItem>).detail;
      if (!item?.id) return;
      setItems((current) =>
        current.some((candidate) => candidate.id === item.id)
          ? sortNvidiaContextItemsByOrder(current, orderedItemIds)
          : [item, ...current],
      );
      setOrderedItemIds((current) =>
        current.includes(item.id) ? current : [item.id, ...current],
      );
    }

    window.addEventListener(nvidiaContextUpdatedEvent, syncContextItem);
    return () => window.removeEventListener(nvidiaContextUpdatedEvent, syncContextItem);
  }, [orderedItemIds, setOrderedItemIds]);

  async function addContextItem({
    file,
    visibility,
    contextText = "",
    sourceType = "user_upload",
  }: {
    file: File;
    visibility: NvidiaDocumentVisibility;
    contextText?: string;
    sourceType?: NvidiaContextItemType;
  }) {
    const uploadBody = new FormData();
    uploadBody.append("file", file, file.name);
    uploadBody.append("visibility", visibility);
    uploadBody.append("contextText", contextText);
    uploadBody.append("sourceType", sourceType);

    const response = await fetch("/api/sharepoint/documents", {
      method: "POST",
      body: uploadBody,
    });
    const data = (await response.json()) as {
      document?: unknown;
      error?: string;
    };

    if (!response.ok || !isNvidiaContextItem(data.document)) {
      throw new Error(data.error || "Could not upload file to SharePoint.");
    }

    const uploadedItem = data.document;
    setItems((current) => [uploadedItem, ...current]);
    setOrderedItemIds((current) =>
      current.includes(uploadedItem.id)
        ? current
        : [uploadedItem.id, ...current],
    );
    window.dispatchEvent(
      new CustomEvent(nvidiaContextUpdatedEvent, { detail: uploadedItem }),
    );
    return uploadedItem;
  }

  function addLocalContextItem(item: NvidiaContextDraftItem) {
    const nextItem: NvidiaContextItem = {
      ...item,
      sharePointItemId: "",
      sharePointDriveId: "",
      sharePointUrl: "",
      libraryPath: `pending-mcp-sync/${item.fileName}`,
      uploadedBy: "Local pending MCP sync",
    };
    setItems((current) => [nextItem, ...current]);
    setOrderedItemIds((current) =>
      current.includes(nextItem.id) ? current : [nextItem.id, ...current],
    );
    window.dispatchEvent(
      new CustomEvent(nvidiaContextUpdatedEvent, { detail: nextItem }),
    );
    return nextItem;
  }

  function deleteContextItem(itemId: string) {
    setItems((current) => current.filter((item) => item.id !== itemId));
    setHiddenItemIds((current) =>
      current.includes(itemId) ? current : [...current, itemId],
    );
    setOrderedItemIds((current) => current.filter((orderedItemId) => orderedItemId !== itemId));
  }

  function reorderContextItem(sourceItemId: string, targetItemId: string) {
    if (sourceItemId === targetItemId) return;

    setItems((current) => {
      const sourceIndex = current.findIndex((item) => item.id === sourceItemId);
      const targetIndex = current.findIndex((item) => item.id === targetItemId);

      if (sourceIndex < 0 || targetIndex < 0) return current;

      const nextItems = [...current];
      const [movedItem] = nextItems.splice(sourceIndex, 1);
      nextItems.splice(targetIndex, 0, movedItem);
      setOrderedItemIds(nextItems.map((item) => item.id));
      return nextItems;
    });
  }

  return [
    items,
    addContextItem,
    refreshItems,
    loading,
    error,
    addLocalContextItem,
    deleteContextItem,
    reorderContextItem,
  ] as const;
}

function useFollowUp() {
  const [followUp, setFollowUp] = useSharedJsonState<FollowUpState>(
    followUpStorageKey,
    {},
    (value) =>
      Object.fromEntries(
        Object.entries(value).map(([key, entry]) => [
          key,
          {
            priority: entry.priority,
            updatedAt: entry.updatedAt ?? new Date().toISOString(),
          },
        ]),
      ) as FollowUpState,
  );

  function setPriority(
    key: string,
    priority?: "high" | "medium" | "low",
  ) {
    setFollowUp((current) => {
      const next = { ...current };

      if (!priority) {
        delete next[key];
        return next;
      }

      next[key] = {
        priority,
        updatedAt: new Date().toISOString(),
      };
      return next;
    });
  }

  return [followUp, setPriority] as const;
}

function useCollections() {
  const [collections, setCollections] = useSharedJsonState<CollectionsState>(
    collectionsStorageKey,
    {},
  );

  function createCollection(name: string) {
    const trimmed = name.trim();
    if (!trimmed) return;
    const now = new Date().toISOString();
    const id = crypto.randomUUID();
    setCollections((current) => ({
      ...current,
      [id]: {
        id,
        name: trimmed,
        itemKeys: [],
        createdAt: now,
        updatedAt: now,
      },
    }));
  }

  function renameCollection(id: string, name: string) {
    const trimmed = name.trim();
    if (!trimmed) return;
    setCollections((current) => {
      const collection = current[id];
      if (!collection) return current;
      return {
        ...current,
        [id]: {
          ...collection,
          name: trimmed,
          updatedAt: new Date().toISOString(),
        },
      };
    });
  }

  function deleteCollection(id: string) {
    setCollections((current) => {
      const next = { ...current };
      delete next[id];
      return next;
    });
  }

  function toggleCollectionItem(collectionId: string, itemKey: string) {
    setCollections((current) => {
      const collection = current[collectionId];
      if (!collection) return current;
      const hasItem = collection.itemKeys.includes(itemKey);
      return {
        ...current,
        [collectionId]: {
          ...collection,
          itemKeys: hasItem
            ? collection.itemKeys.filter((key) => key !== itemKey)
            : [...collection.itemKeys, itemKey],
          updatedAt: new Date().toISOString(),
        },
      };
    });
  }

  return [collections, createCollection, renameCollection, deleteCollection, toggleCollectionItem] as const;
}

export function PageShell({
  activePath,
  children,
  presentationMode = false,
}: {
  activePath: string;
  children: React.ReactNode;
  presentationMode?: boolean;
}) {
  return (
    <main className="min-h-screen bg-[#f5f4ef] text-zinc-950">
      <header className="sticky top-0 z-30 border-b border-zinc-200 bg-[#fbfaf6]/95 backdrop-blur">
        <div className="mx-auto flex max-w-7xl flex-col gap-3 px-5 py-3 lg:px-8">
          <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
          <Link
            className="max-w-[18rem] rounded text-base font-semibold leading-tight tracking-tight outline-none transition focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2 focus-visible:ring-offset-[#fbfaf6] sm:max-w-none sm:text-lg"
            href="/"
          >
            Data Center Strategy Command Center
          </Link>
          {presentationMode ? (
            <div className="rounded border border-zinc-300 bg-white px-3 py-1.5 text-sm font-medium text-zinc-600">
              Presentation Mode
            </div>
          ) : (
            <div className="flex flex-col gap-3 sm:flex-row sm:items-center">
              <nav className="flex gap-1 overflow-x-auto text-sm text-zinc-600">
                {navItems.map(([label, href]) => (
                  <Link
                    className={`whitespace-nowrap rounded px-3 py-1.5 outline-none transition hover:bg-white hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2 focus-visible:ring-offset-[#fbfaf6] ${
                      activePath === href
                        ? "bg-white font-medium text-zinc-950 shadow-sm"
                        : ""
                    }`}
                    href={href}
                    key={href}
                  >
                    {label}
                  </Link>
                ))}
              </nav>
              <CommandCenterSearch />
            </div>
          )}
        </div>
        </div>
      </header>
      {children}
      {activePath !== "/admin" ? <AIAdvisorWidget pageLabel={labelForPath(activePath)} /> : null}
    </main>
  );
}

const advisorStarterPrompts = [
  "What does this AI factory thesis unlock beyond data centers?",
  "Where is the real strategic bottleneck?",
  "What would make this a platform, not just a property strategy?",
];

function AIAdvisorWidget({ pageLabel }: { pageLabel: string }) {
  const [open, setOpen] = useState(false);
  const [input, setInput] = useState("");
  const [, addNvidiaContextItem, , , , addLocalNvidiaContextItem] = useNvidiaContextLibrary();
  const [messages, setMessages] = useState<AdvisorMessage[]>(() => {
    if (typeof window === "undefined") return [];
    try {
      const stored = window.localStorage.getItem(aiAdvisorStorageKey);
      if (!stored) return [];
      const parsed = JSON.parse(stored) as AdvisorMessage[];
      return parsed.filter(
        (message) =>
          typeof message.id === "string" &&
          (message.role === "user" || message.role === "assistant") &&
          typeof message.content === "string",
      );
    } catch {
      return [];
    }
  });
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [savedMessageId, setSavedMessageId] = useState("");

  useEffect(() => {
    try {
      window.localStorage.setItem(aiAdvisorStorageKey, JSON.stringify(messages.slice(-20)));
    } catch {
      // Local persistence is helpful, but the advisor should keep working without it.
    }
  }, [messages]);

  async function sendMessage(messageText = input) {
    const trimmed = messageText.trim();
    if (!trimmed || loading) return;

    const messageIndex = messages.length;
    const userMessage: AdvisorMessage = {
      id: `user-${messageIndex}`,
      role: "user",
      content: trimmed,
    };
    const nextMessages = [...messages, userMessage];

    setMessages(nextMessages);
    setInput("");
    setError("");
    setLoading(true);

    try {
      const response = await fetch("/api/ai-advisor", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          message: trimmed,
          messages: messages.slice(-6),
          pageContext: {
            label: pageLabel,
          },
        }),
      });
      const data = (await response.json()) as { reply?: string; error?: string };

      if (!response.ok || !data.reply) {
        throw new Error(data.error || "AI Advisor is unavailable.");
      }

      setMessages([
        ...nextMessages,
        {
          id: `assistant-${messageIndex}`,
          role: "assistant",
          content: data.reply,
        },
      ]);
    } catch (sendError) {
      setError(sendError instanceof Error ? sendError.message : "AI Advisor is unavailable.");
    } finally {
      setLoading(false);
    }
  }

  async function saveAdvisorOutput(message: AdvisorMessage) {
    if (message.role !== "assistant" || pageLabel !== "NVIDIA Strategy") return;
    const fileName = `ai-advisor-output-${new Date().toISOString().replace(/[:.]/g, "-")}.txt`;
    const file = new File([message.content], fileName, { type: "text/plain" });
    const now = new Date().toISOString();

    try {
      await addNvidiaContextItem({
        file,
        visibility: "library_plus_context",
        contextText: message.content,
        sourceType: "advisor_output",
      });
      setSavedMessageId(message.id);
      window.setTimeout(() => setSavedMessageId(""), 2200);
    } catch {
      addLocalNvidiaContextItem({
        id: `advisor-output-${crypto.randomUUID()}`,
        title: `Jensen output - ${formatTimestamp(now)}`,
        fileName,
        uploadedAt: now,
        sourceType: "advisor_output",
        visibility: "library_plus_context",
        mimeType: "text/plain",
        sizeBytes: file.size,
        status: "pending_mcp_sync",
        tags: ["Jensen output", "pending MCP sync"],
        contextText: `${message.content}\n\nPending SharePoint sync. Runtime SharePoint credentials are required for this output to be visible to everyone automatically.`,
      });
      setSavedMessageId(message.id);
      window.setTimeout(() => setSavedMessageId(""), 2200);
    }
  }

  return (
    <div className="fixed right-5 top-24 z-50 flex flex-col items-end gap-3 lg:right-8">
      {open ? (
        <section className="flex max-h-[min(38rem,calc(100vh-6rem))] w-[min(23rem,calc(100vw-2rem))] flex-col overflow-hidden rounded-md border border-zinc-200 bg-[#fbfaf6] shadow-2xl shadow-zinc-950/15">
          <div className="border-b border-zinc-200 px-4 py-3">
            <div className="flex items-start justify-between gap-3">
              <div>
                <h2 className="text-sm font-semibold text-zinc-950">AI Advisor</h2>
                <p className="mt-0.5 text-xs font-medium text-zinc-600">
                  AI Factory & Physical AI Strategy Partner
                </p>
              </div>
              <button
                aria-label="Close AI Advisor"
                className="rounded border border-zinc-200 bg-white px-2 py-1 text-xs font-medium text-zinc-600 transition hover:border-zinc-300 hover:text-zinc-950 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-zinc-900"
                onClick={() => setOpen(false)}
                type="button"
              >
                Close
              </button>
            </div>
            <p className="mt-2 text-[11px] leading-4 text-zinc-500">
              Fictional internal strategy advisor. Not an official NVIDIA representative.
            </p>
          </div>

          <div className="flex-1 space-y-3 overflow-y-auto px-4 py-3">
            {messages.length ? (
              messages.map((message) => (
                <div
                  className={`rounded-md border px-3 py-2 text-sm leading-5 ${
                    message.role === "assistant"
                      ? "border-zinc-200 bg-white text-zinc-800"
                      : "border-zinc-900 bg-zinc-950 text-white"
                  }`}
                  key={message.id}
                >
                  <p>{message.content}</p>
                  {message.role === "assistant" && pageLabel === "NVIDIA Strategy" ? (
                    <button
                      className="mt-2 rounded border border-zinc-200 bg-zinc-50 px-2 py-1 text-xs font-medium text-zinc-600 transition hover:border-zinc-400 hover:text-zinc-950 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-zinc-900"
                      onClick={() => saveAdvisorOutput(message)}
                      type="button"
                    >
                      {savedMessageId === message.id
                        ? "Saved to NVIDIA context"
                        : "Save to NVIDIA context"}
                    </button>
                  ) : null}
                </div>
              ))
            ) : (
              <div className="rounded-md border border-zinc-200 bg-white px-3 py-2 text-sm leading-5 text-zinc-700">
                Start with the strategic bottleneck. Keep it concrete.
              </div>
            )}
            {loading ? (
              <p className="text-xs font-medium uppercase tracking-[0.12em] text-zinc-500">
                Thinking
              </p>
            ) : null}
            {error ? (
              <p className="rounded-md border border-red-200 bg-red-50 px-3 py-2 text-sm text-red-700">
                {error}
              </p>
            ) : null}
          </div>

          <div className="border-t border-zinc-200 px-4 py-3">
            <div className="mb-3 flex flex-wrap gap-1.5">
              {advisorStarterPrompts.map((prompt) => (
                <button
                  className="rounded border border-zinc-200 bg-white px-2 py-1 text-left text-[11px] font-medium leading-4 text-zinc-600 transition hover:border-zinc-400 hover:text-zinc-950 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-zinc-900"
                  disabled={loading}
                  key={prompt}
                  onClick={() => sendMessage(prompt)}
                  type="button"
                >
                  {prompt}
                </button>
              ))}
            </div>
            <form
              className="flex gap-2"
              onSubmit={(event) => {
                event.preventDefault();
                sendMessage();
              }}
            >
              <label className="sr-only" htmlFor="ai-advisor-input">
                Message AI Advisor
              </label>
              <input
                className="min-w-0 flex-1 rounded border border-zinc-300 bg-white px-3 py-2 text-sm text-zinc-900 outline-none transition placeholder:text-zinc-400 focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                id="ai-advisor-input"
                onChange={(event) => setInput(event.target.value)}
                placeholder="Ask the strategic question..."
                value={input}
              />
              <button
                className="rounded bg-zinc-950 px-3 py-2 text-sm font-semibold text-white transition hover:bg-zinc-800 disabled:cursor-not-allowed disabled:bg-zinc-300"
                disabled={loading || !input.trim()}
                type="submit"
              >
                Send
              </button>
            </form>
          </div>
        </section>
      ) : null}

      <button
        aria-expanded={open}
        aria-label={open ? "Close AI Advisor" : "Open AI Advisor"}
        className="h-16 w-16 overflow-hidden rounded-full border border-zinc-300 bg-white bg-cover bg-center shadow-lg shadow-zinc-950/15 outline-none transition hover:scale-105 focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2 focus-visible:ring-offset-[#f5f4ef]"
        onClick={() => setOpen((current) => !current)}
        style={{ backgroundImage: "url('/jensen-avatar.png')" }}
        type="button"
      />
    </div>
  );
}

function labelForPath(path: string) {
  if (path === "/nvidia-strategy") return "NVIDIA Strategy";
  if (path === "/notes") return "Notes";
  if (path === "/issue-map" || path === "/") return "Issue Map";
  return "Command Center";
}

function NvidiaSectionCollaborationNote({
  sectionId,
  note,
  onUpdate,
}: {
  sectionId: string;
  note?: NvidiaSectionNote;
  onUpdate: (sectionId: string, text: string) => void;
}) {
  const [draft, setDraft] = useState(note?.text ?? "");
  const [open, setOpen] = useState(Boolean(note?.text?.trim()));

  const savedText = note?.text ?? "";
  const hasUnsavedChanges = draft !== savedText;
  const hasSavedNote = Boolean(savedText.trim());

  return (
    <div className="mt-4 rounded border border-zinc-200 bg-[#fbfbf8]">
      <button
        aria-expanded={open}
        className="flex w-full items-center justify-between gap-3 px-4 py-3 text-left outline-none transition hover:bg-zinc-50 focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-zinc-900"
        onClick={() => setOpen((current) => !current)}
        type="button"
      >
        <span>
          <span className="block text-xs font-semibold uppercase tracking-[0.14em] text-zinc-500">
            Collaboration note
          </span>
          <span className="mt-1 block text-xs text-zinc-400">
            {hasSavedNote
              ? `Saved note${note?.updatedAt ? ` · Updated ${formatTimestamp(note.updatedAt)}` : ""}`
              : "Add note"}
          </span>
        </span>
        <span className="rounded border border-zinc-200 bg-white px-2.5 py-1 text-xs font-semibold text-zinc-500">
          {open ? "Collapse" : "Expand"}
        </span>
      </button>
      {open ? (
        <div className="border-t border-zinc-200 p-4">
          <textarea
            className="min-h-20 w-full rounded border border-zinc-200 bg-white p-3 text-sm leading-6 text-zinc-800 outline-none transition placeholder:text-zinc-400 focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
            onChange={(event) => setDraft(event.target.value)}
            placeholder="Capture the judgment call: what is wrong, what must be sharper, or what Jensen should pressure-test next..."
            value={draft}
          />
          <div className="mt-3 flex items-center justify-between gap-3">
            <p className="text-xs text-zinc-400">
              {hasUnsavedChanges ? "Unsaved changes" : hasSavedNote ? "Saved" : ""}
            </p>
            <button
              className="rounded bg-zinc-950 px-3 py-1.5 text-xs font-semibold text-white transition hover:bg-zinc-800 disabled:cursor-not-allowed disabled:bg-zinc-300"
              disabled={!hasUnsavedChanges}
              onClick={() => onUpdate(sectionId, draft)}
              type="button"
            >
              Save note
            </button>
          </div>
        </div>
      ) : null}
    </div>
  );
}

function NvidiaBackToTopLink() {
  return (
    <a
      className="shrink-0 rounded border border-zinc-200 bg-white px-2.5 py-1 text-xs font-semibold text-zinc-500 transition hover:border-zinc-400 hover:text-zinc-950 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-zinc-900"
      href="#nvidia-top"
    >
      Back to top
    </a>
  );
}

function NvidiaArticleHeading({
  eyebrow,
  title,
}: {
  eyebrow: string;
  title: string;
}) {
  return (
    <div className="flex flex-col gap-3 sm:flex-row sm:items-start sm:justify-between">
      <div className="min-w-0">
        <p className="text-xs font-semibold uppercase tracking-[0.16em] text-zinc-500">
          {eyebrow}
        </p>
        <h3 className="mt-2 text-lg font-semibold">{title}</h3>
      </div>
      <NvidiaBackToTopLink />
    </div>
  );
}

function EditableNvidiaBox({
  boxId,
  title,
  text,
  edits,
  onSave,
  className = "rounded border border-zinc-200 bg-zinc-50 p-4",
  titleClassName = "text-sm font-semibold text-zinc-900",
  textClassName = "mt-2 text-sm leading-6 text-zinc-700",
}: {
  boxId: string;
  title?: string;
  text: string;
  edits: NvidiaEditableBoxes;
  onSave: (boxId: string, text: string) => void;
  className?: string;
  titleClassName?: string;
  textClassName?: string;
}) {
  const savedText = edits[boxId]?.text ?? text;
  const [editing, setEditing] = useState(false);
  const [draft, setDraft] = useState(savedText);

  return (
    <div className={className}>
      <div className="flex items-start justify-between gap-3">
        <div className="min-w-0 flex-1">
          {title ? <h4 className={titleClassName}>{title}</h4> : null}
          {editing ? (
            <textarea
              className="mt-2 min-h-28 w-full rounded border border-zinc-200 bg-white p-3 text-sm leading-6 text-zinc-800 outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
              onChange={(event) => setDraft(event.target.value)}
              value={draft}
            />
          ) : (
            <p className={title ? textClassName : textClassName.replace("mt-2 ", "")}>
              {savedText}
            </p>
          )}
        </div>
        <button
          aria-label={editing ? "Close editor" : "Edit box"}
          className="shrink-0 rounded border border-zinc-200 bg-white px-2 py-1 text-xs font-semibold text-zinc-500 transition hover:border-zinc-400 hover:text-zinc-950 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-zinc-900"
          onClick={() => {
            if (!editing) setDraft(savedText);
            setEditing((current) => !current);
          }}
          type="button"
        >
          {editing ? "Close" : "✎"}
        </button>
      </div>
      {editing ? (
        <div className="mt-3 flex justify-end gap-2">
          <button
            className="rounded border border-zinc-300 bg-white px-3 py-1.5 text-xs font-semibold text-zinc-600 transition hover:border-zinc-500 hover:text-zinc-950"
            onClick={() => {
              setDraft(savedText);
              setEditing(false);
            }}
            type="button"
          >
            Cancel
          </button>
          <button
            className="rounded bg-zinc-950 px-3 py-1.5 text-xs font-semibold text-white transition hover:bg-zinc-800 disabled:cursor-not-allowed disabled:bg-zinc-300"
            disabled={draft === savedText}
            onClick={() => {
              onSave(boxId, draft);
              setEditing(false);
            }}
            type="button"
          >
            Save
          </button>
        </div>
      ) : null}
    </div>
  );
}

function CommandCenterSearch() {
  const [enrichment] = useEnrichment();
  const [contentOverrides] = useContentOverrides();
  const [manualIssues] = useManualIssues();
  const [manualSections] = useManualSections();
  const [notes] = useNotes();
  const [nvidiaContextItems] = useNvidiaContextLibrary();
  const [followUp] = useFollowUp();
  const [collections] = useCollections();
  const [query, setQuery] = useState("");
  const [focused, setFocused] = useState(false);

  const results = useMemo(
    () =>
      buildSearchResults(
        query,
        enrichment,
        notes,
        followUp,
        collections,
        contentOverrides,
        manualIssues,
        manualSections,
        nvidiaContextItems,
      ),
    [query, enrichment, notes, followUp, collections, contentOverrides, manualIssues, manualSections, nvidiaContextItems],
  );
  const trimmedQuery = query.trim();
  const showPanel = focused && trimmedQuery.length > 0;

  return (
    <div
      className="relative w-full sm:w-72"
      onBlur={(event) => {
        if (!event.currentTarget.contains(event.relatedTarget)) {
          setFocused(false);
        }
      }}
    >
      <label className="sr-only" htmlFor="command-center-search">
        Search
      </label>
      <input
        className="w-full rounded border border-zinc-300 bg-white px-3 py-1.5 text-sm text-zinc-900 outline-none transition placeholder:text-zinc-400 focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
        id="command-center-search"
        onChange={(event) => setQuery(event.target.value)}
        onFocus={() => setFocused(true)}
        placeholder="Search issues, notes, or NVIDIA strategy..."
        value={query}
      />
      {showPanel ? (
        <div className="absolute right-0 top-full z-40 mt-2 max-h-96 w-full overflow-y-auto rounded-md border border-zinc-200 bg-white p-2 shadow-lg sm:w-[28rem]">
          {results.length ? (
            <div className="space-y-1">
              {results.map((result) => (
                <Link
                  className="block rounded p-3 outline-none transition hover:bg-zinc-50 focus-visible:ring-2 focus-visible:ring-zinc-900"
                  href={result.href}
                  key={result.id}
                  onClick={() => setFocused(false)}
                >
                  <span className="block text-sm font-semibold text-zinc-950">
                    {result.title}
                  </span>
                  <span className="mt-0.5 block text-xs font-medium uppercase tracking-[0.12em] text-zinc-500">
                    {result.section}
                    {result.markedForFollowUp ? " · Follow-up" : ""}
                  </span>
                  <span className="mt-2 block text-sm leading-5 text-zinc-600">
                    <HighlightedExcerpt excerpt={result.excerpt} query={trimmedQuery} />
                  </span>
                  {result.collectionNames?.length ? (
                    <span className="mt-2 block text-xs text-zinc-400">
                      In {result.collectionNames.join(", ")}
                    </span>
                  ) : null}
                </Link>
              ))}
            </div>
          ) : (
            <p className="p-3 text-sm text-zinc-500">No matches found.</p>
          )}
        </div>
      ) : null}
    </div>
  );
}

function HighlightedExcerpt({
  excerpt,
  query,
}: {
  excerpt: string;
  query: string;
}) {
  const matchIndex = excerpt.toLowerCase().indexOf(query.toLowerCase());
  if (matchIndex < 0) return excerpt;

  const before = excerpt.slice(0, matchIndex);
  const match = excerpt.slice(matchIndex, matchIndex + query.length);
  const after = excerpt.slice(matchIndex + query.length);

  return (
    <>
      {before}
      <mark className="rounded bg-yellow-100 px-0.5 text-zinc-950">{match}</mark>
      {after}
    </>
  );
}

function PrioritySelector({
  priority,
  onChange,
}: {
  priority?: "high" | "medium" | "low";
  onChange: (priority?: "high" | "medium" | "low") => void;
}) {
  const options: Array<["high" | "medium" | "low", string]> = [
    ["high", "High"],
    ["medium", "Medium"],
    ["low", "Low"],
  ];

  return (
    <div className="flex items-center gap-2">
      <span className="text-xs font-medium text-zinc-500">Priority</span>
      <div className="flex rounded border border-zinc-300 bg-white p-1">
        {options.map(([value, label]) => (
          <button
            className={`rounded px-2.5 py-1 text-xs font-medium outline-none transition focus-visible:ring-2 focus-visible:ring-zinc-900 ${
              priority === value
                ? "bg-zinc-950 text-white"
                : "text-zinc-600 hover:bg-zinc-50 hover:text-zinc-950"
            }`}
            key={value}
            onClick={() => onChange(priority === value ? undefined : value)}
            type="button"
          >
            {label}
          </button>
        ))}
      </div>
    </div>
  );
}

function CollectionPicker({
  collections,
  itemKey,
  onToggleCollectionItem,
}: {
  collections: Collection[];
  itemKey: string;
  onToggleCollectionItem: (collectionId: string) => void;
}) {
  if (!collections.length) return null;

  return (
    <div className="mb-4 rounded border border-dashed border-zinc-300 bg-zinc-50 p-3">
      <p className="text-xs font-semibold uppercase tracking-[0.12em] text-zinc-500">
        Collections
      </p>
      <div className="mt-2 flex flex-wrap gap-2">
        {collections.map((collection) => {
          const active = collection.itemKeys.includes(itemKey);
          return (
            <button
              className={`rounded border px-2.5 py-1.5 text-xs font-medium outline-none transition focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2 ${
                active
                  ? "border-zinc-400 bg-zinc-100 text-zinc-800"
                  : "border-zinc-300 bg-white text-zinc-600 hover:border-zinc-500 hover:text-zinc-950"
              }`}
              key={collection.id}
              onClick={() => onToggleCollectionItem(collection.id)}
              type="button"
            >
              {active ? "Remove from " : "Add to "}
              {collection.name}
            </button>
          );
        })}
      </div>
    </div>
  );
}

function useHashHighlight(validIds: string[]) {
  const [highlightedId, setHighlightedId] = useState("");

  useEffect(() => {
    function highlightFromHash() {
      const hashId = window.location.hash.replace("#", "");
      if (!hashId || !validIds.includes(hashId)) return;

      setHighlightedId(hashId);
      window.setTimeout(() => {
        document.getElementById(hashId)?.scrollIntoView({
          behavior: "smooth",
          block: "center",
        });
      }, 80);
      window.setTimeout(() => setHighlightedId(""), 2200);
    }

    highlightFromHash();
    window.addEventListener("hashchange", highlightFromHash);
    return () => window.removeEventListener("hashchange", highlightFromHash);
  }, [validIds]);

  return highlightedId;
}

export function ControlCenterPage() {
  return <IssueMapPage />;
}

export function IssueMapPage() {
  const [expandedIssue, setExpandedIssue] = useState<string>("");
  const [enrichment] = useEnrichment();
  const [contentOverrides, setContentOverrides] = useContentOverrides();
  const [manualIssues, setManualIssues] = useManualIssues();
  const [manualSections, setManualSections] = useManualSections();
  const [followUp, setPriority] = useFollowUp();
  const [collections, , , , toggleCollectionItem] = useCollections();
  const pathname = usePathname();
  const presentationState = usePresentationState();
  const issueAnchorIds = useMemo(
    () => [
      ...allIssues.map(getIssueAnchorId),
      ...compactManualIssues(manualIssues).map(getManualIssueAnchorId),
      ...compactManualSections(manualSections).map(getManualSectionAnchorId),
    ],
    [manualIssues, manualSections],
  );
  const highlightedIssueId = useHashHighlight(issueAnchorIds);
  const presentationMode = presentationState?.mode === "issue-map";
  const currentPath = pathname === "/issue-map" ? "/issue-map" : "/";
  const exitHref = currentPath;
  const collectionList = useMemo(() => orderedCollections(collections), [collections]);
  const compactedManualIssues = useMemo(
    () => compactManualIssues(manualIssues),
    [manualIssues],
  );
  const compactedManualSections = useMemo(
    () => compactManualSections(manualSections),
    [manualSections],
  );
  const manualSectionOptions = useMemo(
    () => getManualIssueSectionOptions(compactedManualSections),
    [compactedManualSections],
  );
  const mapSelectorCards = useMemo(
    () =>
      issueSections.map((section) => ({
        id: section.id,
        title: section.title,
        subtitle:
          section.id === "external"
            ? "Utilities, ESAs, regulatory backlash, entitlements, customer dynamics, and supply chain."
            : section.id === "internal"
              ? "Accountability, organization, development readiness, entitlements, construction, customer coverage, and data center expertise."
              : "NVIDIA, capital formation, power infrastructure, infill edge data centers, NeoClouds, frontier AI customers, and business plan refresh.",
        count:
          section.issues.length +
          getManualIssuesForSection(compactedManualIssues, section.id).length,
      })),
    [compactedManualIssues],
  );

  function createManualSection(title: string, description: string) {
    const now = new Date().toISOString();
    const section = compactManualSection({
      id: crypto.randomUUID(),
      title,
      description,
      createdAt: now,
      updatedAt: now,
    });

    setManualSections((current) => [...current, section]);
    window.setTimeout(() => {
      window.location.hash = getManualSectionAnchorId(section);
    }, 0);
  }

  function updateManualSection(sectionId: string, fields: Partial<ManualSection>) {
    if (fields.title !== undefined && !fields.title.trim()) return;
    setManualSections((current) =>
      current.map((section) =>
        section.id === sectionId
          ? compactManualSection({
              ...section,
              ...fields,
              updatedAt: new Date().toISOString(),
            })
          : section,
      ),
    );
  }

  function deleteManualSection(sectionId: string) {
    const sectionKey = `manual-section:${sectionId}` as const;
    setManualSections((current) =>
      current.filter((section) => section.id !== sectionId),
    );
    setManualIssues((current) =>
      current.map((issue) =>
        issue.section === sectionKey
          ? compactManualIssue({
              ...issue,
              section: undefined,
              updatedAt: new Date().toISOString(),
            })
          : issue,
      ),
    );
  }

  function createManualIssue(fields: ManualIssueFormFields) {
    const now = new Date().toISOString();
    const issue: ManualIssue = compactManualIssue({
      id: crypto.randomUUID(),
      title: fields.title,
      section: fields.section === "unassigned" ? undefined : fields.section,
      description: fields.description,
      discussed: fields.discussed,
      openSpace: fields.openSpace,
      adminNotes: fields.adminNotes,
      trackingPerson: fields.trackingPerson,
      trackingDate: fields.trackingDate,
      trackingOutcome: fields.trackingOutcome,
      createdAt: now,
      updatedAt: now,
      editedBy: "Admin",
    });

    setManualIssues((current) => [...current, issue]);
    setExpandedIssue(getManualIssueAnchorId(issue));
    window.setTimeout(() => {
      window.location.hash = getManualIssueAnchorId(issue);
    }, 0);
  }

  function updateManualIssue(issueId: string, fields: Partial<ManualIssue>) {
    if (fields.title !== undefined && !fields.title.trim()) return;

    setManualIssues((current) =>
      current.map((issue) =>
        issue.id === issueId
          ? compactManualIssue({
              ...issue,
              ...fields,
              section:
                fields.section === undefined && "section" in fields
                  ? undefined
                  : fields.section ?? issue.section,
              updatedAt: new Date().toISOString(),
              editedBy: "Admin",
            })
          : issue,
      ),
    );
  }

  function deleteManualIssue(issueId: string) {
    setManualIssues((current) => current.filter((issue) => issue.id !== issueId));
    setExpandedIssue("");
  }

  useEffect(() => {
    function openIssueFromHash() {
      const issueId = window.location.hash.replace("#", "");
      if (issueAnchorIds.includes(issueId)) {
        setExpandedIssue(issueId);
      }
    }

    openIssueFromHash();
    window.addEventListener("hashchange", openIssueFromHash);
    return () => window.removeEventListener("hashchange", openIssueFromHash);
  }, [issueAnchorIds]);

  return (
    <PageShell activePath="/" presentationMode={presentationMode}>
      <section className="mx-auto max-w-7xl px-5 py-10 lg:px-8" id="top">
        {presentationMode ? (
          <div className="flex items-start justify-between gap-4">
            <SectionHeader
              eyebrow="Issue Map"
              title="Meeting-derived issue architecture"
              copy="External constraints, internal capability questions, then growth and strategic model opportunities."
            />
            <div className="flex flex-wrap justify-end gap-2">
              <Link
                className="rounded border border-zinc-300 bg-white px-3 py-1.5 text-sm font-medium text-zinc-700 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
                href={exitHref}
              >
                Exit
              </Link>
            </div>
          </div>
        ) : (
          <div className="rounded-lg border border-zinc-200 bg-[#fbfaf6] px-5 py-6 shadow-sm sm:px-6">
            <div className="flex flex-col gap-4 lg:flex-row lg:items-start lg:justify-between">
              <div className="max-w-3xl">
                <p className="text-xs font-semibold uppercase tracking-[0.16em] text-red-700">
                  Issue Map
                </p>
                <h1 className="mt-2 text-3xl font-semibold tracking-tight text-zinc-950 sm:text-4xl">
                  Data Center Strategy Command Center
                </h1>
                <p className="mt-3 max-w-2xl text-sm leading-6 text-zinc-600">
                  June 10 issue map for Damon and Will to build out over time.
                </p>
              </div>
            </div>

            <div className="mt-6 grid gap-3 lg:grid-cols-3">
              {mapSelectorCards.map((card) => (
                <Link
                  className="group rounded-md border border-zinc-200 bg-white px-4 py-4 outline-none transition hover:border-zinc-300 hover:bg-zinc-50 focus-visible:ring-2 focus-visible:ring-zinc-900"
                  href={`#${card.id}`}
                  key={card.id}
                >
                  <div className="flex items-start justify-between gap-3">
                    <div>
                      <h2 className="text-base font-semibold tracking-tight text-zinc-950">
                        {card.title}
                      </h2>
                      <p className="mt-2 text-sm leading-6 text-zinc-600">
                        {card.subtitle}
                      </p>
                    </div>
                    <div className="flex shrink-0 flex-col items-end gap-3">
                      <span className="rounded border border-zinc-200 bg-zinc-50 px-2 py-1 text-xs font-medium text-zinc-600">
                        {card.count}
                      </span>
                      <span className="text-xs font-medium uppercase tracking-[0.14em] text-zinc-500 transition group-hover:text-zinc-800">
                        Open map
                      </span>
                    </div>
                  </div>
                </Link>
              ))}
            </div>
          </div>
        )}

        {!presentationMode ? (
          <div className="mt-6">
            <AdminEntryPanel
              onCreateIssue={createManualIssue}
              onCreateSection={createManualSection}
              sectionOptions={manualSectionOptions}
            />
          </div>
        ) : null}

        <div className={`mt-10 ${presentationMode ? "space-y-10" : "space-y-14"}`}>
          {issueSections.map((section, sectionIndex) => (
            <section
              className={`grid gap-5 border-t border-zinc-200 pt-8 first:border-t-0 first:pt-0 ${
                presentationMode ? "lg:grid-cols-[16rem_1fr]" : "lg:grid-cols-[18rem_1fr]"
              }`}
              id={section.id}
              key={section.id}
              style={{ scrollMarginTop: "8.5rem" }}
            >
              <div className="lg:sticky lg:top-24 lg:self-start">
                <p className="text-xs font-semibold uppercase tracking-[0.16em] text-red-700">
                  Map {sectionIndex + 1}
                </p>
                <h3 className="mt-2 text-3xl font-semibold tracking-tight">
                  {section.title}
                </h3>
                <p className="mt-4 text-sm leading-7 text-zinc-600">
                  {section.intro}
                </p>
                <Link
                  className="mt-4 inline-flex rounded border border-zinc-300 bg-white px-3 py-1.5 text-xs font-medium text-zinc-600 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
                  href="#top"
                >
                  Return to top
                </Link>
              </div>
              <div className="grid gap-3">
                {section.issues.map((issue, issueIndex) => (
                  presentationMode ? (
                    <IssuePresentationCard
                      adminFields={enrichment[issue.id]}
                      collectionNames={orderedCollections(collections)
                        .filter((collection) => collection.itemKeys.includes(getIssueCollectionKey(issue)))
                        .map((collection) => collection.name)}
                      contentOverride={contentOverrides[issue.id]}
                      priority={followUp[getIssueFollowUpKey(issue)]?.priority}
                      issue={issue}
                      issueNumber={`${sectionIndex + 1}.${issueIndex + 1}`}
                      key={issue.id}
                    />
                  ) : (
                    <IssueCard
                      adminFields={enrichment[issue.id]}
                      expanded={expandedIssue === issue.id}
                      priority={followUp[getIssueFollowUpKey(issue)]?.priority}
                      highlighted={highlightedIssueId === getIssueAnchorId(issue)}
                      contentOverride={contentOverrides[issue.id]}
                      issue={issue}
                      issueNumber={`${sectionIndex + 1}.${issueIndex + 1}`}
                      key={issue.id}
                      presentationMode={false}
                      onUpdateContent={(field, value) => {
                        setContentOverrides((current) => {
                          const currentIssueFields = current[issue.id] ?? {};
                          const nextMetadata = {
                            ...(currentIssueFields.metadata ?? {}),
                          };

                          if (contentFieldLabels.some(([contentField]) => contentField === field) && value.trim()) {
                            nextMetadata[field] = {
                              updatedAt: new Date().toISOString(),
                              editedBy: "Admin",
                            };
                          } else if (contentFieldLabels.some(([contentField]) => contentField === field)) {
                            delete nextMetadata[field];
                          }

                          const nextIssueFields = compactContentOverride({
                            ...currentIssueFields,
                            [field]: value,
                            metadata: nextMetadata,
                          });
                          const next = { ...current };

                          if (Object.keys(nextIssueFields).length) {
                            next[issue.id] = nextIssueFields;
                          } else {
                            delete next[issue.id];
                          }

                          return next;
                        });
                      }}
                      onToggle={() =>
                        setExpandedIssue((current) =>
                          current === issue.id ? "" : issue.id,
                        )
                      }
                    />
                  )
                ))}
                {getManualIssuesForSection(compactedManualIssues, section.id).map((issue, manualIndex) =>
                  presentationMode ? (
                    <ManualIssuePresentationCard
                      collectionNames={collectionList
                        .filter((collection) =>
                          collection.itemKeys.includes(getManualIssueCollectionKey(issue)),
                        )
                        .map((collection) => collection.name)}
                      priority={followUp[getManualIssueFollowUpKey(issue)]?.priority}
                      issue={issue}
                      issueNumber={`${sectionIndex + 1}.${section.issues.length + manualIndex + 1}`}
                      key={issue.id}
                    />
                  ) : (
                    <ManualIssueCard
                      collectionNames={collectionList
                        .filter((collection) =>
                          collection.itemKeys.includes(getManualIssueCollectionKey(issue)),
                        )
                        .map((collection) => collection.name)}
                      collections={collectionList}
                      expanded={expandedIssue === getManualIssueAnchorId(issue)}
                      priority={followUp[getManualIssueFollowUpKey(issue)]?.priority}
                      highlighted={highlightedIssueId === getManualIssueAnchorId(issue)}
                      issue={issue}
                      issueNumber={`${sectionIndex + 1}.${section.issues.length + manualIndex + 1}`}
                      key={issue.id}
                      sectionOptions={manualSectionOptions}
                      onDelete={() => deleteManualIssue(issue.id)}
                      onToggleCollectionItem={(collectionId) =>
                        toggleCollectionItem(collectionId, getManualIssueCollectionKey(issue))
                      }
                      onSetPriority={(priority) =>
                        setPriority(getManualIssueFollowUpKey(issue), priority)
                      }
                      onToggle={() =>
                        setExpandedIssue((current) =>
                          current === getManualIssueAnchorId(issue)
                            ? ""
                            : getManualIssueAnchorId(issue),
                        )
                      }
                      onUpdate={(fields) => updateManualIssue(issue.id, fields)}
                    />
                  ),
                )}
              </div>
            </section>
          ))}
          {compactedManualSections.map((section, sectionIndex) => (
            <section
              className={`grid gap-5 border-t border-zinc-200 pt-8 ${
                presentationMode ? "lg:grid-cols-[16rem_1fr]" : "lg:grid-cols-[18rem_1fr]"
              }`}
              id={getManualSectionAnchorId(section)}
              key={section.id}
              style={{ scrollMarginTop: "8.5rem" }}
            >
              <ManualSectionHeader
                presentationMode={presentationMode}
                section={section}
                sectionNumber={issueSections.length + sectionIndex + 1}
                onDelete={() => deleteManualSection(section.id)}
                onUpdate={(fields) => updateManualSection(section.id, fields)}
              />
              <div className="grid gap-3">
                {getManualIssuesForSection(
                  compactedManualIssues,
                  getManualSectionKey(section),
                ).map((issue, issueIndex) =>
                  presentationMode ? (
                    <ManualIssuePresentationCard
                      collectionNames={collectionList
                        .filter((collection) =>
                          collection.itemKeys.includes(getManualIssueCollectionKey(issue)),
                        )
                        .map((collection) => collection.name)}
                      priority={followUp[getManualIssueFollowUpKey(issue)]?.priority}
                      issue={issue}
                      issueNumber={`${issueSections.length + sectionIndex + 1}.${issueIndex + 1}`}
                      key={issue.id}
                    />
                  ) : (
                    <ManualIssueCard
                      collectionNames={collectionList
                        .filter((collection) =>
                          collection.itemKeys.includes(getManualIssueCollectionKey(issue)),
                        )
                        .map((collection) => collection.name)}
                      collections={collectionList}
                      expanded={expandedIssue === getManualIssueAnchorId(issue)}
                      priority={followUp[getManualIssueFollowUpKey(issue)]?.priority}
                      highlighted={highlightedIssueId === getManualIssueAnchorId(issue)}
                      issue={issue}
                      issueNumber={`${issueSections.length + sectionIndex + 1}.${issueIndex + 1}`}
                      key={issue.id}
                      sectionOptions={manualSectionOptions}
                      onDelete={() => deleteManualIssue(issue.id)}
                      onToggleCollectionItem={(collectionId) =>
                        toggleCollectionItem(collectionId, getManualIssueCollectionKey(issue))
                      }
                      onSetPriority={(priority) =>
                        setPriority(getManualIssueFollowUpKey(issue), priority)
                      }
                      onToggle={() =>
                        setExpandedIssue((current) =>
                          current === getManualIssueAnchorId(issue)
                            ? ""
                            : getManualIssueAnchorId(issue),
                        )
                      }
                      onUpdate={(fields) => updateManualIssue(issue.id, fields)}
                    />
                  ),
                )}
              </div>
            </section>
          ))}
          {getManualIssuesForSection(compactedManualIssues, "unassigned").length ? (
            <section
              className={`grid gap-5 border-t border-zinc-200 pt-8 ${
                presentationMode ? "lg:grid-cols-[16rem_1fr]" : "lg:grid-cols-[18rem_1fr]"
              }`}
              id="unassigned"
              style={{ scrollMarginTop: "8.5rem" }}
            >
              <div>
                <p className="text-xs font-semibold uppercase tracking-[0.16em] text-zinc-500">
                  Added issues
                </p>
                <h3 className="mt-2 text-2xl font-semibold tracking-tight">
                  Unassigned
                </h3>
              </div>
              <div className="grid gap-3">
                {getManualIssuesForSection(compactedManualIssues, "unassigned").map((issue, index) =>
                  presentationMode ? (
                    <ManualIssuePresentationCard
                      collectionNames={collectionList
                        .filter((collection) =>
                          collection.itemKeys.includes(getManualIssueCollectionKey(issue)),
                        )
                        .map((collection) => collection.name)}
                      priority={followUp[getManualIssueFollowUpKey(issue)]?.priority}
                      issue={issue}
                      issueNumber={`U.${index + 1}`}
                      key={issue.id}
                    />
                  ) : (
                    <ManualIssueCard
                      collectionNames={collectionList
                        .filter((collection) =>
                          collection.itemKeys.includes(getManualIssueCollectionKey(issue)),
                        )
                        .map((collection) => collection.name)}
                      collections={collectionList}
                      expanded={expandedIssue === getManualIssueAnchorId(issue)}
                      priority={followUp[getManualIssueFollowUpKey(issue)]?.priority}
                      highlighted={highlightedIssueId === getManualIssueAnchorId(issue)}
                      issue={issue}
                      issueNumber={`U.${index + 1}`}
                      key={issue.id}
                      sectionOptions={manualSectionOptions}
                      onDelete={() => deleteManualIssue(issue.id)}
                      onToggleCollectionItem={(collectionId) =>
                        toggleCollectionItem(collectionId, getManualIssueCollectionKey(issue))
                      }
                      onSetPriority={(priority) =>
                        setPriority(getManualIssueFollowUpKey(issue), priority)
                      }
                      onToggle={() =>
                        setExpandedIssue((current) =>
                          current === getManualIssueAnchorId(issue)
                            ? ""
                            : getManualIssueAnchorId(issue),
                        )
                      }
                      onUpdate={(fields) => updateManualIssue(issue.id, fields)}
                    />
                  ),
                )}
              </div>
            </section>
          ) : null}
        </div>
      </section>
    </PageShell>
  );
}

export function NvidiaStrategyPage() {
  const [notes, setNotes] = useNotes();
  const [
    nvidiaContextItems,
    ,
    refreshNvidiaContextItems,
    nvidiaContextLoading,
    nvidiaContextError,
    addLocalNvidiaContextItem,
    deleteNvidiaContextItem,
    reorderNvidiaContextItem,
  ] = useNvidiaContextLibrary();
  const [followUp, setPriority] = useFollowUp();
  const [collections, , , , toggleCollectionItem] = useCollections();
  const [nvidiaSectionNotes, updateNvidiaSectionNote] = useNvidiaSectionNotes();
  const [nvidiaBoxEdits, saveNvidiaBoxEdit] = useNvidiaEditableBoxes();
  const [nvidiaNoteText, setNvidiaNoteText] = useState("");
  const [selectedContextFile, setSelectedContextFile] = useState<File | null>(null);
  const [contextText, setContextText] = useState("");
  const [contextUploadError, setContextUploadError] = useState("");
  const [contextUploading, setContextUploading] = useState(false);
  const [draggedNvidiaContextId, setDraggedNvidiaContextId] = useState("");
  const nvidiaNotes = useMemo(
    () => notes.filter((note) => note.tag === "NVIDIA Strategy"),
    [notes],
  );
  const nvidiaContextAnchorIds = useMemo(
    () => nvidiaContextItems.map(getNvidiaContextAnchorId),
    [nvidiaContextItems],
  );
  const nvidiaNoteAnchorIds = useMemo(
    () => nvidiaNotes.map(getNoteAnchorId),
    [nvidiaNotes],
  );
  const nvidiaAnchorIds = useMemo(
    () => [...nvidiaNoteAnchorIds, ...nvidiaContextAnchorIds],
    [nvidiaNoteAnchorIds, nvidiaContextAnchorIds],
  );
  const collectionList = useMemo(() => orderedCollections(collections), [collections]);
  const highlightedItemId = useHashHighlight(nvidiaAnchorIds);

  function addNvidiaNote() {
    const trimmed = nvidiaNoteText.trim();
    if (!trimmed) return;
    const now = new Date();
    setNotes((current) => [
      {
        id: crypto.randomUUID(),
        text: trimmed,
        tag: "NVIDIA Strategy",
        createdAt: now.toLocaleString([], {
          month: "short",
          day: "numeric",
          hour: "numeric",
          minute: "2-digit",
        }),
        updatedAt: now.toISOString(),
        editedBy: "Admin",
      },
      ...current,
    ]);
    setNvidiaNoteText("");
  }

  async function addNvidiaFileContext() {
    if (!selectedContextFile) return;
    setContextUploading(true);
    setContextUploadError("");

    try {
      addLocalNvidiaContextItem({
        id: `pending-${crypto.randomUUID()}`,
        title: selectedContextFile.name.replace(/\.[^.]+$/, "").replaceAll("_", " "),
        fileName: selectedContextFile.name,
        uploadedAt: new Date().toISOString(),
        sourceType: "user_upload",
        visibility: "library_plus_context",
        mimeType: selectedContextFile.type || "application/octet-stream",
        sizeBytes: selectedContextFile.size,
        status: "pending_mcp_sync",
        tags: ["pending MCP sync"],
        contextText:
          contextText.trim() ||
          "Selected locally. Use Codex MCP sync to upload this file to SharePoint.",
      });
      setSelectedContextFile(null);
      setContextText("");
    } catch (uploadError) {
      setContextUploadError(
        uploadError instanceof Error
          ? uploadError.message
          : "Could not add file to the local list.",
      );
    } finally {
      setContextUploading(false);
    }
  }

  return (
    <PageShell activePath="/nvidia-strategy">
      <section className="mx-auto max-w-7xl px-5 py-10 lg:px-8" id="nvidia-top">
        <SectionHeader
          eyebrow="NVIDIA Strategy"
          title="NVIDIA Strategy"
          copy="A working area for the NVIDIA AI Factory thesis: where Prologis has a right to play, what NVIDIA must contribute, and what demand-side proof points would make the strategy real."
        />

        <nav className="mt-6 flex gap-2 overflow-x-auto border-y border-zinc-200 py-3">
          {nvidiaPageNavItems.map(([label, anchorId]) => (
            <a
              className="whitespace-nowrap rounded border border-zinc-200 bg-white px-3 py-1.5 text-xs font-semibold text-zinc-600 transition hover:border-zinc-400 hover:text-zinc-950 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-zinc-900"
              href={`#${anchorId}`}
              key={anchorId}
            >
              {label}
            </a>
          ))}
        </nav>

        <article className="mt-6 rounded-md border border-zinc-200 bg-white p-6" id="nvidia-thesis">
          <NvidiaArticleHeading
            eyebrow="Thesis"
            title="Compute commoditizes. Trusted access to physical operations does not."
          />
          <p className="mt-4 text-sm leading-7 text-zinc-700">
            AI factories make intelligence. It has to run somewhere, and logistics is
            the largest unautomated surface there is. NVIDIA makes the intelligence but
            owns no physical demand. Software can model a warehouse but cannot touch the
            building, the power, or the yard. Prologis sits on both sides: we develop
            the campuses that produce intelligence and operate the warehouses that
            consume it. The bet is the bridge between them.
          </p>
          <EditableNvidiaBox
            boxId="nvidia-thesis-callout"
            className="mt-5 rounded border border-zinc-200 bg-[#fbfbf8] p-4"
            edits={nvidiaBoxEdits}
            onSave={saveNvidiaBoxEdit}
            text="The risk is two separate bets, powered land and warehouse software, sold as one strategy. Real test: does owning the demand side change how we underwrite the supply side? Name the specific edge, demand signal, faster conversion, cheaper capital, or it is two businesses on one slide."
            textClassName="text-sm leading-6 text-zinc-700"
          />
          <NvidiaSectionCollaborationNote
            note={nvidiaSectionNotes["nvidia-thesis"]}
            onUpdate={updateNvidiaSectionNote}
            sectionId="nvidia-thesis"
          />
        </article>

        <article className="mt-6 rounded-md border border-zinc-200 bg-white p-6" id="nvidia-right-to-play">
          <NvidiaArticleHeading
            eyebrow="Right to Play"
            title="What is ours to defend, and what we are overstating"
          />
          <div className="mt-4 grid gap-3 lg:grid-cols-3">
            {[
              [
                "Physical infrastructure",
                "Power on a timeline is the scarce asset, not land. Interconnection position, utility relationships, entitlement, and capital to carry years of development before revenue. Hard to replicate at AI-factory scale. But it is a real-estate edge, not an intelligence edge. It wins the campus, not the product inside it.",
              ],
              [
                "Logistics operating context",
                "We see what compute providers cannot: facility fit, labor, throughput, automation readiness, whether a customer will actually change how they work. It cannot be bought, only accumulated. Today it lives in people's heads. Encode it into the engine or it stays consulting, not a moat.",
              ],
              [
                "Customer access",
                "We are in the room before the RFP exists. But access is not permission. A lease grants nothing about their data or their workflow. Every data-dependent claim has to earn that trust on its own. Assuming the lease carries it is how this quietly fails.",
              ],
            ].map(([title, copy]) => (
              <EditableNvidiaBox
                boxId={`nvidia-right-to-play-${title.toLowerCase().replaceAll(" ", "-")}`}
                edits={nvidiaBoxEdits}
                key={title}
                onSave={saveNvidiaBoxEdit}
                text={copy}
                title={title}
              />
            ))}
          </div>
          <NvidiaSectionCollaborationNote
            note={nvidiaSectionNotes["nvidia-right-to-play"]}
            onUpdate={updateNvidiaSectionNote}
            sectionId="nvidia-right-to-play"
          />
        </article>

        <article className="mt-6 rounded-md border border-zinc-200 bg-white p-6" id="nvidia-partnership">
          <NvidiaArticleHeading
            eyebrow="NVIDIA Partnership"
            title="Real only if each side removes a constraint the other cannot"
          />
          <div className="mt-4 grid gap-4 lg:grid-cols-2">
            <EditableNvidiaBox
              boxId="nvidia-partnership-nvidia"
              edits={nvidiaBoxEdits}
              onSave={saveNvidiaBoxEdit}
              text="Allocation and demand signal, the two things only they can give. Plus a reference architecture we can underwrite and simulation primitives we will not build. Co-marketing does not count."
              title="What NVIDIA must actually provide"
            />
            <EditableNvidiaBox
              boxId="nvidia-partnership-prologis"
              edits={nvidiaBoxEdits}
              onSave={saveNvidiaBoxEdit}
              text="Powered-land execution they cannot do, logistics context that turns generic compute demand into named workloads, and trusted access to the consumption side, the one thing they cannot manufacture or buy."
              title="What Prologis must actually provide"
            />
          </div>
          <EditableNvidiaBox
            boxId="nvidia-partnership-callout"
            className="mt-4 rounded border border-zinc-200 bg-[#fbfbf8] p-4"
            edits={nvidiaBoxEdits}
            onSave={saveNvidiaBoxEdit}
            text="Test it against an investment memo. Did NVIDIA commit something scarce, engineering, allocation, co-authored blueprints, joint go-to-market, or just signal intent? Scarce commitment means reference partner. Intent means logo #47."
            textClassName="text-sm leading-6 text-zinc-700"
          />
          <NvidiaSectionCollaborationNote
            note={nvidiaSectionNotes["nvidia-partnership"]}
            onUpdate={updateNvidiaSectionNote}
            sectionId="nvidia-partnership"
          />
        </article>

        <article className="mt-6 rounded-md border border-zinc-200 bg-white p-6" id="nvidia-ai-factory">
          <NvidiaArticleHeading
            eyebrow="AI Factory Platform"
            title="Underwrite it, do not narrate it"
          />
          <p className="mt-4 text-sm leading-7 text-zinc-700">
            It is investable when the facts are specific: which campus, which power
            path, which design, which named demand, which capital partner, who carries
            ramp risk. Otherwise it is a compute story on our balance sheet. Rule: one
            campus should clear an investment committee on its own. Underwrite the
            shell separately from the compute, never blended.
          </p>
          <div className="mt-4 grid gap-3 lg:grid-cols-3">
            {[
              [
                "power-path",
                "Power path: contracted vs speculative, queue position, and the gap between power-ready and customer-ready that we would carry. Power timing is the constraint, not land.",
              ],
              [
                "demand-proof",
                "Demand proof: named workloads or customers, not AI demand is large. The bar is a counterparty willing to commit.",
              ],
              [
                "risk-sharing",
                "Risk sharing: what NVIDIA, customers, or capital partners commit before we build power, in dollars, allocation, or take-or-pay. That is where speculative becomes shared-risk.",
              ],
            ].map(([boxId, item]) => (
              <EditableNvidiaBox
                boxId={`nvidia-ai-factory-${boxId}`}
                className="rounded border border-zinc-200 bg-zinc-50 p-3"
                edits={nvidiaBoxEdits}
                key={boxId}
                onSave={saveNvidiaBoxEdit}
                text={item}
                textClassName="text-sm leading-6 text-zinc-700"
              />
            ))}
          </div>
          <NvidiaSectionCollaborationNote
            note={nvidiaSectionNotes["nvidia-ai-factory"]}
            onUpdate={updateNvidiaSectionNote}
            sectionId="nvidia-ai-factory"
          />
        </article>

        <article className="mt-6 rounded-md border border-zinc-200 bg-white p-6" id="nvidia-simulation">
          <NvidiaArticleHeading
            eyebrow="Simulation Engine"
            title="Win one workflow before claiming a platform"
          />
          <p className="mt-4 text-sm leading-7 text-zinc-700">
            Start narrow: turn messy RFPs and requirements into a canonical model that
            improves design, sharpens cost tradeoffs, and cuts customer response from
            months to hours. Real, paid pain today. We win it because we see the RFPs
            and hold the judgment. The product is the engineering, not the rendering.
          </p>
          <EditableNvidiaBox
            boxId="nvidia-simulation-callout"
            className="mt-4 rounded border border-zinc-200 bg-[#fbfbf8] p-4"
            edits={nvidiaBoxEdits}
            onSave={saveNvidiaBoxEdit}
            text="Earn the expansion in order, design twin, simulation, operating twin, agentic optimization. Each step unlocked by proving the last: data quality, customer value, workflow ownership, data rights. Do not claim the operating twin before the design twin earns the data. The compounding asset is operational data across many facilities, which no one else can assemble, earned one workflow at a time."
            textClassName="text-sm leading-6 text-zinc-700"
          />
          <NvidiaSectionCollaborationNote
            note={nvidiaSectionNotes["nvidia-simulation"]}
            onUpdate={updateNvidiaSectionNote}
            sectionId="nvidia-simulation"
          />
        </article>

        <article className="mt-6 rounded-md border border-zinc-200 bg-white p-6" id="nvidia-questions">
          <NvidiaArticleHeading
            eyebrow="Strategic Questions"
            title="Questions that should change the strategy if answered honestly"
          />
          <div className="mt-4 grid gap-4 lg:grid-cols-2">
            {nvidiaStrategicIssueGroups.map((group) => (
              <article className="rounded border border-zinc-200 bg-zinc-50 p-4" key={group.title}>
                <h4 className="text-sm font-semibold text-zinc-900">{group.title}</h4>
                <div className="mt-3 space-y-3">
                  {group.issues.map((issue, issueIndex) => (
                    <EditableNvidiaBox
                      boxId={`nvidia-question-${group.title.toLowerCase().replaceAll(" ", "-")}-${issueIndex}`}
                      className="rounded border border-zinc-200 bg-white p-3"
                      edits={nvidiaBoxEdits}
                      key={issue}
                      onSave={saveNvidiaBoxEdit}
                      text={issue}
                      textClassName="text-sm leading-6 text-zinc-700"
                    />
                  ))}
                </div>
              </article>
            ))}
          </div>
          <NvidiaSectionCollaborationNote
            note={nvidiaSectionNotes["nvidia-questions"]}
            onUpdate={updateNvidiaSectionNote}
            sectionId="nvidia-questions"
          />
        </article>

        <article className="mt-6 rounded-md border border-zinc-200 bg-white p-6" id="nvidia-library">
          <div className="flex flex-col gap-6 lg:flex-row lg:items-start">
            <div className="lg:w-2/5">
              <div className="flex items-start justify-between gap-3">
                <h3 className="text-lg font-semibold">Context Library</h3>
                <NvidiaBackToTopLink />
              </div>
              <p className="mt-1 text-sm leading-6 text-zinc-500">
                Add NVIDIA working documents to the shared SharePoint context library.
              </p>
              <div className="mt-4 rounded border border-zinc-200 bg-zinc-50 p-4">
                <label
                  className="block text-xs font-semibold uppercase tracking-[0.12em] text-zinc-500"
                  htmlFor="nvidia-context-file"
                >
                  File
                </label>
                <input
                  className="mt-2 w-full rounded border border-zinc-300 bg-white px-3 py-2 text-sm text-zinc-700 file:mr-3 file:rounded file:border-0 file:bg-zinc-100 file:px-3 file:py-1.5 file:text-sm file:font-medium file:text-zinc-700"
                  id="nvidia-context-file"
                  onChange={(event) => {
                    setSelectedContextFile(event.target.files?.[0] ?? null);
                    setContextUploadError("");
                  }}
                  type="file"
                />
                <textarea
                  className="mt-4 min-h-28 w-full rounded border border-zinc-200 bg-white p-3 text-sm outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) => setContextText(event.target.value)}
                  placeholder="Optional context note or pasted excerpt..."
                  value={contextText}
                />
                <button
                  className="mt-3 rounded bg-zinc-950 px-4 py-2 text-sm font-medium text-white outline-none transition hover:bg-zinc-800 focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2 disabled:bg-zinc-300"
                  disabled={!selectedContextFile || contextUploading}
                  onClick={addNvidiaFileContext}
                  type="button"
                >
                  {contextUploading ? "Uploading..." : "Add file"}
                </button>
                {contextUploadError ? (
                  <p className="mt-3 rounded border border-red-200 bg-red-50 px-3 py-2 text-sm text-red-700">
                    {contextUploadError}
                  </p>
                ) : null}
                <p className="mt-3 text-xs leading-5 text-zinc-500">
                  Files are added as library context and synced to SharePoint through MCP.
                </p>
              </div>
            </div>
            <div className="min-w-0 flex-1">
              <div className="flex items-center justify-between gap-3">
                <h4 className="text-sm font-semibold text-zinc-900">
                  NVIDIA documents and saved outputs
                </h4>
                <div className="flex items-center gap-3">
                  <span className="hidden text-xs font-medium text-zinc-400 sm:inline">
                    Admin: drag cards to reorder
                  </span>
                  <span className="text-xs font-medium text-zinc-500">
                    {nvidiaContextItems.length} item{nvidiaContextItems.length === 1 ? "" : "s"}
                  </span>
                  <button
                    className="rounded border border-zinc-200 px-2 py-1 text-xs font-medium text-zinc-500 transition hover:border-zinc-400 hover:text-zinc-950 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-zinc-900"
                    onClick={refreshNvidiaContextItems}
                    type="button"
                  >
                    Refresh
                  </button>
                </div>
              </div>
              {nvidiaContextLoading ? (
                <p className="mt-3 rounded border border-zinc-200 bg-zinc-50 p-3 text-sm text-zinc-500">
                  Loading SharePoint documents...
                </p>
              ) : null}
              {nvidiaContextError ? (
                <p className="mt-3 rounded border border-red-200 bg-red-50 p-3 text-sm text-red-700">
                  {nvidiaContextError}
                </p>
              ) : null}
              <div className="mt-3 grid gap-3">
                {nvidiaContextItems.map((item) => (
                  <article
                    draggable
                    onDragEnd={() => setDraggedNvidiaContextId("")}
                    onDragOver={(event) => {
                      event.preventDefault();
                      event.dataTransfer.dropEffect = "move";
                    }}
                    onDragStart={(event) => {
                      event.dataTransfer.effectAllowed = "move";
                      event.dataTransfer.setData("text/plain", item.id);
                      setDraggedNvidiaContextId(item.id);
                    }}
                    onDrop={(event) => {
                      event.preventDefault();
                      const sourceItemId =
                        event.dataTransfer.getData("text/plain") || draggedNvidiaContextId;
                      if (sourceItemId) reorderNvidiaContextItem(sourceItemId, item.id);
                      setDraggedNvidiaContextId("");
                    }}
                    className={`rounded-md border p-4 transition ${
                      draggedNvidiaContextId === item.id
                        ? "border-zinc-300 bg-zinc-50 opacity-70"
                        : highlightedItemId === getNvidiaContextAnchorId(item)
                        ? "border-zinc-900 bg-[#fbfbf8] shadow-sm"
                        : "border-zinc-200 bg-white hover:border-zinc-300"
                    }`}
                    id={getNvidiaContextAnchorId(item)}
                    key={item.id}
                  >
                    <div className="flex gap-3">
                      <div className="flex shrink-0 flex-col items-center gap-2">
                        <span className="cursor-grab rounded border border-zinc-200 px-1.5 py-0.5 text-[9px] font-semibold uppercase tracking-[0.12em] text-zinc-400">
                          Drag
                        </span>
                        <div className="flex h-11 w-11 items-center justify-center rounded border border-zinc-200 bg-zinc-50 text-[11px] font-semibold uppercase tracking-[0.12em] text-zinc-500">
                          {item.fileName.split(".").pop()?.slice(0, 4) || "DOC"}
                        </div>
                      </div>
                      <div className="min-w-0 flex-1">
                        <div className="flex flex-col gap-3 sm:flex-row sm:items-start sm:justify-between">
                          <div className="min-w-0">
                            <h5 className="text-sm font-semibold leading-6 text-zinc-950">
                              {item.sharePointUrl ? (
                                <a
                                  className="rounded outline-none transition hover:text-zinc-600 focus-visible:ring-2 focus-visible:ring-zinc-900"
                                  href={item.sharePointUrl}
                                  rel="noreferrer"
                                  target="_blank"
                                >
                                  {item.title}
                                </a>
                              ) : (
                                item.title
                              )}
                            </h5>
                            {item.contextText ? (
                              <p className="mt-1 max-h-12 overflow-hidden text-sm leading-6 text-zinc-600">
                                {item.contextText}
                              </p>
                            ) : null}
                          </div>
                          <div className="flex shrink-0 items-center gap-2">
                            {item.sharePointUrl ? (
                              <a
                                className="inline-flex rounded border border-zinc-300 bg-white px-3 py-1.5 text-xs font-semibold text-zinc-700 transition hover:border-zinc-500 hover:bg-zinc-50 hover:text-zinc-950 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-zinc-900"
                                href={item.sharePointUrl}
                                rel="noreferrer"
                                target="_blank"
                              >
                                Open in SharePoint
                              </a>
                            ) : null}
                            <button
                              aria-label={`Remove ${item.title} from library view`}
                              className="rounded px-2 py-1.5 text-xs font-medium text-zinc-400 transition hover:bg-red-50 hover:text-red-700 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-red-500"
                              onClick={() => deleteNvidiaContextItem(item.id)}
                              type="button"
                            >
                              Delete
                            </button>
                          </div>
                        </div>
                        <div className="mt-3 flex flex-wrap gap-x-3 gap-y-1 border-t border-zinc-100 pt-2 text-xs text-zinc-400">
                          <span className="max-w-full truncate">{item.fileName}</span>
                          {item.sizeBytes ? <span>{formatFileSize(item.sizeBytes)}</span> : null}
                          <span>Added {formatTimestamp(item.uploadedAt)}</span>
                        </div>
                      </div>
                    </div>
                  </article>
                ))}
              </div>
            </div>
          </div>
        </article>

        <article className="mt-6 rounded-md border border-zinc-200 bg-white p-6" id="nvidia-notes">
          <div className="flex items-start justify-between gap-4">
            <div>
              <h3 className="text-lg font-semibold">Strategy Thread</h3>
              <p className="mt-1 text-sm text-zinc-500">
                Save working thoughts without forcing structure.
              </p>
            </div>
            <NvidiaBackToTopLink />
          </div>
          <textarea
            className="mt-4 min-h-32 w-full rounded border border-zinc-200 bg-zinc-50 p-3 text-sm outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
            onChange={(event) => setNvidiaNoteText(event.target.value)}
            placeholder="Add a thought, question, or hypothesis..."
            value={nvidiaNoteText}
          />
          <button
            className="mt-3 rounded bg-zinc-950 px-4 py-2 text-sm font-medium text-white outline-none transition hover:bg-zinc-800 focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2 disabled:bg-zinc-300"
            disabled={!nvidiaNoteText.trim()}
            onClick={addNvidiaNote}
            type="button"
          >
            Save note
          </button>
          {nvidiaNotes.length ? (
            <div className="mt-5 space-y-3">
              {nvidiaNotes.map((note) => (
                <SavedNoteCard
                  collections={collectionList}
                  priority={followUp[getNoteFollowUpKey(note)]?.priority}
                  collectionNames={collectionList
                    .filter((collection) => collection.itemKeys.includes(getNoteCollectionKey(note)))
                    .map((collection) => collection.name)}
                  highlighted={highlightedItemId === getNoteAnchorId(note)}
                  key={note.id}
                  note={note}
                  onToggleCollectionItem={(collectionId) =>
                    toggleCollectionItem(collectionId, getNoteCollectionKey(note))
                  }
                  onSetPriority={(priority) =>
                    setPriority(getNoteFollowUpKey(note), priority)
                  }
                />
              ))}
            </div>
          ) : null}
        </article>
      </section>
    </PageShell>
  );
}

export function NotesPage() {
  const [notes, setNotes] = useNotes();
  const [contentOverrides] = useContentOverrides();
  const [manualIssues] = useManualIssues();
  const [manualSections] = useManualSections();
  const [followUp, setPriority] = useFollowUp();
  const [collections, createCollection, renameCollection, deleteCollection, toggleCollectionItem] =
    useCollections();
  const presentationState = usePresentationState();
  const [noteText, setNoteText] = useState("");
  const [collectionName, setCollectionName] = useState("");
  const [editingCollectionId, setEditingCollectionId] = useState("");
  const [editingCollectionName, setEditingCollectionName] = useState("");
  const noteAnchorIds = useMemo(() => notes.map(getNoteAnchorId), [notes]);
  const highlightedNoteId = useHashHighlight(noteAnchorIds);
  const collectionList = useMemo(() => orderedCollections(collections), [collections]);
  const presentationCollection =
    presentationState?.mode === "collection"
      ? collections[presentationState.collectionId]
      : null;

  function addNote() {
    const trimmed = noteText.trim();
    if (!trimmed) return;
    const now = new Date();
    setNotes((current) => [
      {
        id: crypto.randomUUID(),
        text: trimmed,
        createdAt: now.toLocaleString([], {
          month: "short",
          day: "numeric",
          hour: "numeric",
          minute: "2-digit",
        }),
        updatedAt: now.toISOString(),
        editedBy: "Admin",
      },
      ...current,
    ]);
    setNoteText("");
  }

  function submitCollection() {
    createCollection(collectionName);
    setCollectionName("");
  }

  function beginRename(collectionId: string, name: string) {
    setEditingCollectionId(collectionId);
    setEditingCollectionName(name);
  }

  function commitRename(collectionId: string) {
    renameCollection(collectionId, editingCollectionName);
    setEditingCollectionId("");
    setEditingCollectionName("");
  }

  return (
    <PageShell activePath="/notes" presentationMode={Boolean(presentationCollection)}>
      <section className="mx-auto max-w-7xl px-5 py-10 lg:px-8">
        {presentationCollection ? (
          <>
            <div className="flex items-start justify-between gap-4">
              <SectionHeader
                eyebrow="Collection"
                title={presentationCollection.name}
                copy="Read-only view for walking through the selected manual group."
              />
              <Link
                className="rounded border border-zinc-300 bg-white px-3 py-1.5 text-sm font-medium text-zinc-700 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
                href="/notes"
              >
                Exit
              </Link>
            </div>
            <PresentationCollectionView
              collection={presentationCollection}
              contentOverrides={contentOverrides}
              manualIssues={manualIssues}
              manualSections={manualSections}
              notes={notes}
            />
          </>
        ) : (
          <>
            <SectionHeader
              eyebrow="Notes"
              title="Follow-up thoughts"
              copy="Capture ideas without forcing structure."
            />
            <div className="mt-6 grid gap-5 lg:grid-cols-[0.95fr_1.05fr]">
              <article className="rounded-md border border-zinc-200 bg-white p-6">
                <label className="text-sm font-medium" htmlFor="general-note">
                  Note text
                </label>
                <textarea
                  className="mt-3 min-h-36 w-full rounded border border-zinc-200 bg-zinc-50 p-3 text-sm outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  id="general-note"
                  onChange={(event) => setNoteText(event.target.value)}
                  placeholder="Capture a thought..."
                  value={noteText}
                />
                <button
                  className="mt-3 rounded bg-zinc-950 px-4 py-2 text-sm font-medium text-white outline-none transition hover:bg-zinc-800 focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2 disabled:bg-zinc-300"
                  disabled={!noteText.trim()}
                  onClick={addNote}
                  type="button"
                >
                  Save note
                </button>
              </article>

              <article className="rounded-md border border-zinc-200 bg-zinc-50 p-6">
                <h3 className="text-lg font-semibold">Saved Notes</h3>
                <div className="mt-4 space-y-3">
                  {notes.length ? (
                    notes.map((note) => (
                      <SavedNoteCard
                        collectionNames={orderedCollections(collections)
                          .filter((collection) => collection.itemKeys.includes(getNoteCollectionKey(note)))
                          .map((collection) => collection.name)}
                        collections={orderedCollections(collections)}
                        priority={followUp[getNoteFollowUpKey(note)]?.priority}
                        highlighted={highlightedNoteId === getNoteAnchorId(note)}
                        key={note.id}
                        note={note}
                        onToggleCollectionItem={(collectionId) =>
                          toggleCollectionItem(collectionId, getNoteCollectionKey(note))
                        }
                        onSetPriority={(priority) =>
                          setPriority(getNoteFollowUpKey(note), priority)
                        }
                      />
                    ))
                  ) : (
                    <p className="text-sm leading-6 text-zinc-500">
                      No notes yet.
                    </p>
                  )}
                </div>
              </article>
            </div>

            <section className="mt-8 rounded-md border border-zinc-200 bg-white p-6" id="collections">
          <div className="flex flex-col gap-2 sm:flex-row sm:items-end sm:justify-between">
            <div>
              <h3 className="text-lg font-semibold">Collections</h3>
              <p className="mt-1 text-sm text-zinc-500">
                Optional manual groups for review and export.
              </p>
            </div>
            <div className="flex gap-2">
              <input
                className="w-full rounded border border-zinc-300 bg-white px-3 py-2 text-sm outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200 sm:w-56"
                onChange={(event) => setCollectionName(event.target.value)}
                placeholder="New collection"
                value={collectionName}
              />
              <button
                className="rounded bg-zinc-950 px-4 py-2 text-sm font-medium text-white outline-none transition hover:bg-zinc-800 focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2 disabled:bg-zinc-300"
                disabled={!collectionName.trim()}
                onClick={submitCollection}
                type="button"
              >
                Add
              </button>
            </div>
          </div>

              {collectionList.length ? (
                <div className="mt-5 grid gap-4 lg:grid-cols-2">
                  {collectionList.map((collection) => {
                    const items = collection.itemKeys
                      .map((itemKey) =>
                        getCollectionItemDescriptor(
                          itemKey,
                          notes,
                          contentOverrides,
                          manualIssues,
                          manualSections,
                        ),
                      )
                      .filter((item): item is NonNullable<typeof item> => Boolean(item));

                    return (
                      <article className="rounded-md border border-zinc-200 bg-zinc-50 p-4" id={`collection-${collection.id}`} key={collection.id}>
                    <div className="flex flex-wrap items-start justify-between gap-3">
                      <div className="min-w-0">
                        {editingCollectionId === collection.id ? (
                          <input
                            className="w-full rounded border border-zinc-300 bg-white px-3 py-2 text-sm outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                            onChange={(event) => setEditingCollectionName(event.target.value)}
                            value={editingCollectionName}
                          />
                        ) : (
                          <h4 className="text-sm font-semibold">{collection.name}</h4>
                        )}
                        <p className="mt-1 text-xs text-zinc-500">
                          {items.length} item{items.length === 1 ? "" : "s"}
                        </p>
                        <p className="mt-1 text-xs text-zinc-400">
                          Last edited {formatTimestamp(collection.updatedAt)}
                        </p>
                      </div>
                        <div className="flex flex-wrap gap-2">
                          {editingCollectionId === collection.id ? (
                            <button
                              className="rounded border border-zinc-300 bg-white px-2.5 py-1.5 text-xs font-medium text-zinc-600 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2"
                              onClick={() => commitRename(collection.id)}
                              type="button"
                          >
                            Save
                          </button>
                        ) : (
                          <button
                            className="rounded border border-zinc-300 bg-white px-2.5 py-1.5 text-xs font-medium text-zinc-600 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2"
                            onClick={() => beginRename(collection.id, collection.name)}
                            type="button"
                          >
                            Rename
                          </button>
                        )}
                        <button
                          className="rounded border border-zinc-300 bg-white px-2.5 py-1.5 text-xs font-medium text-zinc-600 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2"
                          onClick={() => deleteCollection(collection.id)}
                          type="button"
                        >
                          Delete
                        </button>
                      </div>
                    </div>
                    <div className="mt-4 space-y-2">
                      {items.length ? (
                        items.map((item) => (
                          <div className="flex items-start justify-between gap-3 rounded border border-zinc-200 bg-white px-3 py-2" key={item.href}>
                            <div className="min-w-0">
                              <span className="block text-sm font-medium text-zinc-950">
                                {item.title}
                              </span>
                              <span className="block text-xs text-zinc-500">
                                {item.type} · {item.section}
                              </span>
                            </div>
                            <Link className="rounded text-xs text-zinc-500 underline-offset-2 outline-none hover:text-zinc-950 hover:underline focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2" href={item.href}>
                              Open
                            </Link>
                          </div>
                        ))
                      ) : (
                        <p className="text-sm text-zinc-500">No items yet.</p>
                      )}
                    </div>
                  </article>
                );
              })}
            </div>
          ) : (
            <p className="mt-4 text-sm text-zinc-500">No collections yet.</p>
          )}
        </section>
          </>
        )}
      </section>
    </PageShell>
  );
}

export function AdminPage() {
  const [enrichment, setEnrichment] = useEnrichment();
  const [openAdminIssue, setOpenAdminIssue] = useState<string>(allIssues[0].id);
  const [visibleOptionalFields, setVisibleOptionalFields] = useState<
    Partial<Record<string, Array<keyof AdminFields>>>
  >({});

  function updateAdminField(issueId: string, field: keyof AdminFields, value: string) {
    setEnrichment((current) => {
      const currentIssueFields = current[issueId] ?? {};
      const nextMetadata = {
        ...(currentIssueFields.metadata ?? {}),
      };

      if (value.trim()) {
        nextMetadata[field] = {
          updatedAt: new Date().toISOString(),
          editedBy: "Admin",
        };
      } else {
        delete nextMetadata[field];
      }

      const nextIssueFields = compactAdminFields({
        ...currentIssueFields,
        [field]: value,
        metadata: nextMetadata,
      });
      const next = { ...current };

      if (Object.keys(nextIssueFields).length) {
        next[issueId] = nextIssueFields;
      } else {
        delete next[issueId];
      }

      return next;
    });
  }

  function addOptionalField(field: keyof AdminFields) {
    setVisibleOptionalFields((current) => ({
      ...current,
      [openAdminIssue]: Array.from(
        new Set([...(current[openAdminIssue] ?? []), field]),
      ),
    }));
  }

  const savedOptionalFields = Object.keys(enrichment[openAdminIssue] ?? {}).filter(
    (field): field is keyof AdminFields =>
      field !== "notes" &&
      optionalAdminFields.some(([candidate]) => candidate === field),
  );
  const activeOptionalFields = Array.from(
    new Set([...(visibleOptionalFields[openAdminIssue] ?? []), ...savedOptionalFields]),
  );
  const activeOptionalFieldLabels = optionalAdminFields.filter(([field]) =>
    activeOptionalFields.includes(field),
  );
  const availableOptionalFieldLabels = optionalAdminFields.filter(
    ([field]) => !activeOptionalFields.includes(field),
  );

  return (
    <PageShell activePath="/admin">
      <section className="mx-auto max-w-7xl px-5 py-10 lg:px-8">
        <SectionHeader
          eyebrow="Admin"
          title="Simple administration"
          copy="Optional enrichment stays hidden from issue cards until added."
        />

        <div className="mt-6 grid gap-5 lg:grid-cols-[0.8fr_1.2fr]">
          <aside>
            <article className="rounded-md border border-zinc-200 bg-white p-5">
              <p className="text-sm text-zinc-500">Admins</p>
              <h3 className="mt-2 text-xl font-semibold">
                Damon Austin; Will O&apos;Donnell
              </h3>
            </article>
          </aside>

          <article className="rounded-md border border-zinc-200 bg-white p-5">
            <div className="flex flex-col gap-1">
              <label className="text-sm font-medium" htmlFor="admin-issue">
                Issue card
              </label>
              <p className="text-sm text-zinc-500">
                Select one card, then add only the fields that are useful.
              </p>
            </div>
            <select
              className="mt-3 w-full rounded border border-zinc-200 bg-zinc-50 p-3 text-sm outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
              id="admin-issue"
              onChange={(event) => setOpenAdminIssue(event.target.value)}
              value={openAdminIssue}
            >
              {allIssues.map((issue) => (
                <option key={issue.id} value={issue.id}>
                  {issue.title}
                </option>
              ))}
            </select>

            <div className="mt-5 space-y-6">
              <AdminFieldGroup
                fields={[["notes", "Notes", "textarea"]]}
                title="Admin notes"
                enrichment={enrichment}
                issueId={openAdminIssue}
                onUpdate={updateAdminField}
              />
              {activeOptionalFieldLabels.length ? (
                <AdminFieldGroup
                  fields={activeOptionalFieldLabels}
                  title="Optional fields"
                  enrichment={enrichment}
                  issueId={openAdminIssue}
                  onUpdate={updateAdminField}
                />
              ) : null}
              {availableOptionalFieldLabels.length ? (
                <section className="rounded-md border border-dashed border-zinc-300 bg-zinc-50 p-4">
                  <h3 className="text-sm font-semibold">Add optional field</h3>
                  <div className="mt-3 flex flex-wrap gap-2">
                    {availableOptionalFieldLabels.map(([field, label]) => (
                      <button
                        className="rounded border border-zinc-300 bg-white px-3 py-2 text-sm font-medium text-zinc-700 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2"
                        key={field}
                        onClick={() => addOptionalField(field)}
                        type="button"
                      >
                        {label}
                      </button>
                    ))}
                  </div>
                </section>
              ) : null}
            </div>
          </article>
        </div>
      </section>
    </PageShell>
  );
}

function SectionHeader({
  eyebrow,
  title,
  copy,
}: {
  eyebrow: string;
  title: string;
  copy: string;
}) {
  return (
    <div className="max-w-3xl">
      <p className="text-xs font-semibold uppercase tracking-[0.16em] text-zinc-500">
        {eyebrow}
      </p>
      <h2 className="mt-2 text-3xl font-semibold tracking-tight">{title}</h2>
      <p className="mt-3 text-sm leading-7 text-zinc-600">{copy}</p>
    </div>
  );
}

function PresentationCollectionView({
  collection,
  contentOverrides,
  manualIssues,
  manualSections,
  notes,
}: {
  collection: Collection;
  contentOverrides: Record<string, IssueContentOverride>;
  manualIssues: ManualIssue[];
  manualSections: ManualSection[];
  notes: Note[];
}) {
  const orderedItems = collection.itemKeys
    .map((itemKey) =>
      getCollectionItemDescriptor(
        itemKey,
        notes,
        contentOverrides,
        manualIssues,
        manualSections,
      ),
    )
    .filter((item): item is NonNullable<typeof item> => Boolean(item));

  return (
    <section className="mt-8 space-y-6">
      <p className="max-w-3xl text-sm leading-7 text-zinc-600">
        Manual group for screen-sharing. Items appear in the order they were added.
      </p>
      <div className="space-y-4">
        {orderedItems.map((item) => {
          const anchorId = item.href.split("#")[1];
          const issue = allIssues.find((candidate) => candidate.id === anchorId);
          const manualIssue = compactManualIssues(manualIssues).find(
            (candidate) => getManualIssueAnchorId(candidate) === anchorId,
          );
          const note = notes.find(
            (candidate) => getNoteAnchorId(candidate) === anchorId,
          );

          return item.type === "issue" && issue ? (
            <IssuePresentationCard
              adminFields={undefined}
              collectionNames={[collection.name]}
              contentOverride={contentOverrides[issue.id]}
              priority={undefined}
              issue={issue}
              issueNumber=""
              key={item.href}
            />
          ) : item.type === "issue" && manualIssue ? (
            <ManualIssuePresentationCard
              collectionNames={[collection.name]}
              priority={undefined}
              issue={manualIssue}
              issueNumber=""
              key={item.href}
            />
          ) : note ? (
            <SavedNotePresentationCard
              collectionNames={[collection.name]}
              priority={undefined}
              key={item.href}
              note={note}
            />
          ) : null;
        })}
      </div>
    </section>
  );
}

function AdminEntryPanel({
  onCreateIssue,
  onCreateSection,
  sectionOptions,
}: {
  onCreateIssue: (fields: ManualIssueFormFields) => void;
  onCreateSection: (title: string, description: string) => void;
  sectionOptions: Array<[ManualSectionId, string]>;
}) {
  const emptyFields: ManualIssueFormFields = {
    title: "",
    section: "unassigned",
    description: "",
    discussed: "",
    openSpace: "",
    adminNotes: "",
    trackingPerson: "",
    trackingDate: "",
    trackingOutcome: "",
  };
  const [open, setOpen] = useState(false);
  const [mode, setMode] = useState<"issue" | "section">("issue");
  const [fields, setFields] = useState<ManualIssueFormFields>(emptyFields);
  const [sectionTitle, setSectionTitle] = useState("");
  const [sectionDescription, setSectionDescription] = useState("");

  function updateField(field: keyof ManualIssueFormFields, value: string) {
    setFields((current) => ({
      ...current,
      [field]: value,
    }));
  }

  function submitIssue() {
    if (!fields.title.trim()) return;
    onCreateIssue(fields);
    setFields(emptyFields);
    setOpen(false);
  }

  function submitSection() {
    if (!sectionTitle.trim()) return;
    onCreateSection(sectionTitle, sectionDescription);
    setSectionTitle("");
    setSectionDescription("");
    setOpen(false);
  }

  return (
    <section className="rounded-md border border-zinc-200 bg-white p-4">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h3 className="text-sm font-semibold">Admin entry</h3>
          {open ? (
            <p className="mt-1 text-xs text-zinc-500">
              Add a manual issue or section without changing the seeded structure.
            </p>
          ) : null}
        </div>
        <button
          className="rounded border border-zinc-300 bg-white px-3 py-1.5 text-sm font-medium text-zinc-700 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
          onClick={() => setOpen((current) => !current)}
          type="button"
        >
          {open ? "Close" : "Open"}
        </button>
      </div>
      {open ? (
        <div className="mt-4 rounded-md border border-zinc-200 bg-zinc-50 p-4">
          <div className="flex gap-2">
            <button
              className={`rounded border px-3 py-1.5 text-sm font-medium outline-none transition focus-visible:ring-2 focus-visible:ring-zinc-900 ${
                mode === "issue"
                  ? "border-zinc-950 bg-zinc-950 text-white"
                  : "border-zinc-300 bg-white text-zinc-700 hover:border-zinc-500 hover:text-zinc-950"
              }`}
              onClick={() => setMode("issue")}
              type="button"
            >
              Add issue
            </button>
            <button
              className={`rounded border px-3 py-1.5 text-sm font-medium outline-none transition focus-visible:ring-2 focus-visible:ring-zinc-900 ${
                mode === "section"
                  ? "border-zinc-950 bg-zinc-950 text-white"
                  : "border-zinc-300 bg-white text-zinc-700 hover:border-zinc-500 hover:text-zinc-950"
              }`}
              onClick={() => setMode("section")}
              type="button"
            >
              Add section
            </button>
          </div>

          {mode === "issue" ? (
            <div className="mt-4 grid gap-3 md:grid-cols-2">
              <label className="text-sm font-medium">
                Issue name
                <input
                  className="mt-2 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) => updateField("title", event.target.value)}
                  value={fields.title}
                />
              </label>
              <label className="text-sm font-medium">
                Section
                <select
                  className="mt-2 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) =>
                    updateField("section", event.target.value as ManualSectionId)
                  }
                  value={fields.section}
                >
                  {sectionOptions.map(([value, label]) => (
                    <option key={value} value={value}>
                      {label}
                    </option>
                  ))}
                </select>
              </label>
              <label className="text-sm font-medium md:col-span-2">
                Short description
                <textarea
                  className="mt-2 min-h-20 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) => updateField("description", event.target.value)}
                  value={fields.description}
                />
              </label>
              <ManualIssueTextArea
                label="What was discussed"
                onChange={(value) => updateField("discussed", value)}
                value={fields.discussed}
              />
              <ManualIssueTextArea
                label="Open questions / solution space"
                onChange={(value) => updateField("openSpace", value)}
                value={fields.openSpace}
              />
              <label className="text-sm font-medium">
                Person
                <input
                  className="mt-2 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) => updateField("trackingPerson", event.target.value)}
                  value={fields.trackingPerson}
                />
              </label>
              <label className="text-sm font-medium">
                Date
                <input
                  className="mt-2 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) => updateField("trackingDate", event.target.value)}
                  type="date"
                  value={fields.trackingDate}
                />
              </label>
              <label className="text-sm font-medium md:col-span-2">
                Outcome
                <textarea
                  className="mt-2 min-h-20 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) => updateField("trackingOutcome", event.target.value)}
                  value={fields.trackingOutcome}
                />
              </label>
              <label className="text-sm font-medium md:col-span-2">
                Admin notes
                <textarea
                  className="mt-2 min-h-20 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) => updateField("adminNotes", event.target.value)}
                  value={fields.adminNotes}
                />
              </label>
              <div className="flex justify-end gap-2 md:col-span-2">
                <button
                  className="rounded border border-zinc-300 bg-white px-3 py-2 text-sm font-medium text-zinc-700 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
                  onClick={() => {
                    setFields(emptyFields);
                    setOpen(false);
                  }}
                  type="button"
                >
                  Cancel
                </button>
                <button
                  className="rounded border border-zinc-950 bg-zinc-950 px-3 py-2 text-sm font-medium text-white outline-none transition hover:bg-zinc-800 focus-visible:ring-2 focus-visible:ring-zinc-900 disabled:border-zinc-300 disabled:bg-zinc-300"
                  disabled={!fields.title.trim()}
                  onClick={submitIssue}
                  type="button"
                >
                  Save issue
                </button>
              </div>
            </div>
          ) : (
            <div className="mt-4 grid gap-3">
              <label className="text-sm font-medium">
                Section name
                <input
                  className="mt-2 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) => setSectionTitle(event.target.value)}
                  value={sectionTitle}
                />
              </label>
              <label className="text-sm font-medium">
                Short section description
                <textarea
                  className="mt-2 min-h-20 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) => setSectionDescription(event.target.value)}
                  value={sectionDescription}
                />
              </label>
              <div className="flex justify-end gap-2">
                <button
                  className="rounded border border-zinc-300 bg-white px-3 py-2 text-sm font-medium text-zinc-700 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
                  onClick={() => {
                    setSectionTitle("");
                    setSectionDescription("");
                    setOpen(false);
                  }}
                  type="button"
                >
                  Cancel
                </button>
                <button
                  className="rounded border border-zinc-950 bg-zinc-950 px-3 py-2 text-sm font-medium text-white outline-none transition hover:bg-zinc-800 focus-visible:ring-2 focus-visible:ring-zinc-900 disabled:border-zinc-300 disabled:bg-zinc-300"
                  disabled={!sectionTitle.trim()}
                  onClick={submitSection}
                  type="button"
                >
                  Save section
                </button>
              </div>
            </div>
          )}
        </div>
      ) : null}
    </section>
  );
}

function ManualSectionHeader({
  section,
  sectionNumber,
  presentationMode,
  onUpdate,
  onDelete,
}: {
  section: ManualSection;
  sectionNumber: number;
  presentationMode: boolean;
  onUpdate: (fields: Partial<ManualSection>) => void;
  onDelete: () => void;
}) {
  const [editing, setEditing] = useState(false);
  const [confirmDelete, setConfirmDelete] = useState(false);

  return (
    <div className="lg:sticky lg:top-24 lg:self-start">
      <p className="text-xs font-semibold uppercase tracking-[0.16em] text-zinc-500">
        Map {sectionNumber}
      </p>
      <p className="mt-2 text-xs font-medium text-zinc-400">
        Custom section
      </p>
      {editing && !presentationMode ? (
        <div className="mt-3 space-y-3">
          <input
            className="w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
            onChange={(event) => onUpdate({ title: event.target.value })}
            value={section.title}
          />
          <textarea
            className="min-h-20 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
            onChange={(event) => onUpdate({ description: event.target.value })}
            value={section.description ?? ""}
          />
        </div>
      ) : (
        <>
          <h3 className="mt-2 text-3xl font-semibold tracking-tight">
            {section.title}
          </h3>
          {section.description?.trim() ? (
            <p className="mt-4 text-sm leading-7 text-zinc-600">
              {section.description.trim()}
            </p>
          ) : null}
        </>
      )}
      {!presentationMode ? (
        <div className="mt-4 flex flex-wrap gap-2">
          <button
            className="rounded px-2 py-1 text-xs font-medium text-zinc-500 outline-none transition hover:bg-zinc-50 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
            onClick={() => setEditing((current) => !current)}
            type="button"
          >
            {editing ? "Close editor" : "Edit"}
          </button>
          {confirmDelete ? (
            <>
              <button
                className="rounded px-2 py-1 text-xs font-medium text-zinc-500 outline-none transition hover:bg-zinc-50 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
                onClick={onDelete}
                type="button"
              >
                Delete
              </button>
              <button
                className="rounded px-2 py-1 text-xs font-medium text-zinc-500 outline-none transition hover:bg-zinc-50 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
                onClick={() => setConfirmDelete(false)}
                type="button"
              >
                Cancel
              </button>
            </>
          ) : (
            <button
              className="rounded px-2 py-1 text-xs font-medium text-zinc-500 outline-none transition hover:bg-zinc-50 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
              onClick={() => setConfirmDelete(true)}
              type="button"
            >
              Delete
            </button>
          )}
        </div>
      ) : null}
    </div>
  );
}

function ManualIssueTextArea({
  label,
  value,
  onChange,
}: {
  label: string;
  value: string;
  onChange: (value: string) => void;
}) {
  return (
    <label className="text-sm font-medium">
      {label}
      <textarea
        className="mt-2 min-h-24 w-full rounded border border-zinc-200 bg-zinc-50 p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
        onChange={(event) => onChange(event.target.value)}
        value={value}
      />
    </label>
  );
}

function IssuePresentationCard({
  issue,
  issueNumber,
  priority,
  collectionNames,
  adminFields,
  contentOverride,
}: {
  issue: Issue;
  issueNumber: string;
  priority?: "high" | "medium" | "low";
  collectionNames: string[];
  adminFields?: AdminIssueEnrichment;
  contentOverride?: IssueContentOverride;
}) {
  const displayContent = getDisplayedIssueContent(issue, contentOverride);
  const trackingFields: IssueTrackingFields = {
    trackingPerson: contentOverride?.trackingPerson,
    trackingDate: contentOverride?.trackingDate,
    trackingOutcome: contentOverride?.trackingOutcome,
  };
  const visibleAdminFields = enrichmentLabels
    .map(([field]) => [field, adminFields?.[field]] as const)
    .filter(([, value]) => value?.trim());

  return (
    <article className="rounded-md border border-zinc-200 bg-white shadow-sm">
      <div className="border-b border-zinc-200 px-6 py-5">
        <div className="flex items-start justify-between gap-4">
          <div>
            <p className="text-sm font-semibold text-zinc-500">{issueNumber}</p>
            <h4 className="mt-1 text-2xl font-semibold tracking-tight">
              {displayContent.title}
            </h4>
            <p className="mt-2 max-w-4xl text-sm leading-7 text-zinc-600">
              {displayContent.description}
            </p>
            <div className="mt-3 flex flex-wrap gap-2 text-xs text-zinc-500">
              {priority ? <span>Priority: {priority}</span> : null}
              {collectionNames.length ? (
                <span>Collections: {collectionNames.join(", ")}</span>
              ) : null}
            </div>
          </div>
        </div>
      </div>
      <div className="grid gap-6 px-6 py-6 lg:grid-cols-[1fr_1fr_0.8fr]">
        <IssueDetailList title="What was discussed" items={displayContent.discussed} />
        <IssueDetailList
          title="Open questions / solution space"
          items={displayContent.openSpace}
        />
        <IssueTrackingPanel fields={trackingFields} />
        {visibleAdminFields.length ? (
          <div className="rounded-md border border-zinc-200 bg-[#fbfbf8] p-4">
            <h5 className="text-sm font-semibold">Admin notes</h5>
            <div className="mt-3 space-y-3">
              {visibleAdminFields.map(([field, value]) => (
                <div className="rounded border border-zinc-200 bg-white p-3" key={field}>
                  <p className="text-xs font-semibold uppercase tracking-[0.12em] text-zinc-500">
                    {labelForAdminField(field)}
                  </p>
                  <p className="mt-1 whitespace-pre-wrap text-sm leading-6 text-zinc-700">
                    {value}
                  </p>
                  {formatLastEdited(adminFields?.metadata?.[field]) ? (
                    <p className="mt-2 text-xs text-zinc-400">
                      {formatLastEdited(adminFields?.metadata?.[field])}
                    </p>
                  ) : null}
                </div>
              ))}
            </div>
          </div>
        ) : null}
      </div>
    </article>
  );
}

function SavedNotePresentationCard({
  note,
  priority,
  collectionNames,
}: {
  note: Note;
  priority?: "high" | "medium" | "low";
  collectionNames: string[];
}) {
  return (
    <article className="rounded-md border border-zinc-200 bg-white p-6 shadow-sm">
      <div className="flex flex-wrap items-center gap-2 text-xs text-zinc-500">
        <span>{note.createdAt}</span>
        {note.tag ? <span>{note.tag}</span> : null}
        {priority ? <span>Priority: {priority}</span> : null}
        {collectionNames.length ? <span>Collections: {collectionNames.join(", ")}</span> : null}
      </div>
      <p className="mt-3 whitespace-pre-wrap text-base leading-7 text-zinc-700">
        {note.text}
      </p>
      {formatLastEdited(
        {
          updatedAt: note.updatedAt,
          editedBy: note.editedBy,
        },
        note.createdAt,
      ) ? (
        <p className="mt-3 text-xs text-zinc-400">
          {formatLastEdited(
            {
              updatedAt: note.updatedAt,
              editedBy: note.editedBy,
            },
            note.createdAt,
          )}
        </p>
      ) : null}
    </article>
  );
}

function SavedNoteCard({
  note,
  highlighted,
  priority,
  collectionNames,
  collections,
  presentationMode = false,
  onSetPriority,
  onToggleCollectionItem,
}: {
  note: Note;
  highlighted: boolean;
  priority?: "high" | "medium" | "low";
  collectionNames: string[];
  collections: Collection[];
  presentationMode?: boolean;
  onSetPriority: (priority?: "high" | "medium" | "low") => void;
  onToggleCollectionItem: (collectionId: string) => void;
}) {
  const anchorId = getNoteAnchorId(note);
  const lastEdited = formatLastEdited(
    {
      updatedAt: note.updatedAt,
      editedBy: note.editedBy,
    },
    note.createdAt,
  );

  return (
    <div
      className={`group rounded border bg-white p-4 transition ${
        highlighted
          ? "border-amber-400 shadow-md ring-2 ring-amber-200"
          : "border-zinc-200"
      }`}
      id={anchorId}
    >
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-2 text-xs text-zinc-500">
            <span>{note.createdAt}</span>
            {note.tag ? <span>{note.tag}</span> : null}
            {priority ? <span>Priority: {priority}</span> : null}
          </div>
        {!presentationMode ? (
          <div className="flex flex-wrap gap-2">
            <PrioritySelector priority={priority} onChange={onSetPriority} />
          </div>
        ) : null}
      </div>
      <p className="mt-2 whitespace-pre-wrap text-sm leading-6 text-zinc-700">
        {note.text}
      </p>
      {collectionNames.length ? (
        <p className="mt-2 text-xs text-zinc-400">
          Collections: {collectionNames.join(", ")}
        </p>
      ) : null}
      {!presentationMode ? (
        <CollectionPicker
          collections={collections}
          itemKey={getNoteCollectionKey(note)}
          onToggleCollectionItem={onToggleCollectionItem}
        />
      ) : null}
      {lastEdited ? (
        <p className="mt-2 text-xs text-zinc-400">{lastEdited}</p>
      ) : null}
    </div>
  );
}

function ManualIssuePresentationCard({
  issue,
  issueNumber,
  priority,
  collectionNames,
}: {
  issue: ManualIssue;
  issueNumber: string;
  priority?: "high" | "medium" | "low";
  collectionNames: string[];
}) {
  const displayContent = getDisplayedManualIssueContent(issue);

  return (
    <article className="rounded-md border border-zinc-200 bg-white shadow-sm">
      <div className="border-b border-zinc-200 px-6 py-5">
        <p className="text-sm font-semibold text-zinc-500">{issueNumber}</p>
        <h4 className="mt-1 text-2xl font-semibold tracking-tight">
          {displayContent.title}
        </h4>
        {displayContent.description ? (
          <p className="mt-2 max-w-4xl text-sm leading-7 text-zinc-600">
            {displayContent.description}
          </p>
        ) : null}
        <div className="mt-3 flex flex-wrap gap-2 text-xs text-zinc-500">
          {priority ? <span>Priority: {priority}</span> : null}
          {collectionNames.length ? (
            <span>Collections: {collectionNames.join(", ")}</span>
          ) : null}
        </div>
      </div>
      <div className="px-6 py-6">
        <ManualIssueExpandedContent issue={issue} />
      </div>
    </article>
  );
}

function ManualIssueCard({
  issue,
  issueNumber,
  expanded,
  highlighted,
  priority,
  sectionOptions,
  onToggle,
  onUpdate,
  onDelete,
}: {
  issue: ManualIssue;
  issueNumber: string;
  expanded: boolean;
  highlighted: boolean;
  priority?: "high" | "medium" | "low";
  sectionOptions: Array<[ManualSectionId, string]>;
  onToggle: () => void;
  onUpdate: (fields: Partial<ManualIssue>) => void;
  onDelete: () => void;
}) {
  const [editingContent, setEditingContent] = useState(false);
  const [confirmDelete, setConfirmDelete] = useState(false);
  const displayContent = getDisplayedManualIssueContent(issue);

  return (
    <article
      className={`rounded-md border bg-[#fbfbf8] shadow-sm transition ${
        highlighted
          ? "border-amber-400 shadow-md ring-2 ring-amber-200"
          : expanded
            ? "border-zinc-400 shadow-md"
            : "border-zinc-200 hover:border-zinc-300 hover:shadow-md"
      }`}
      id={getManualIssueAnchorId(issue)}
    >
      <button
        aria-expanded={expanded}
        className="grid w-full gap-4 p-5 text-left outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-zinc-900 sm:grid-cols-[4.5rem_1fr_auto] sm:items-start sm:p-6"
        onClick={onToggle}
        type="button"
      >
        <span className="flex h-12 w-12 items-center justify-center rounded border border-zinc-300 bg-white text-sm font-semibold text-zinc-500">
          {issueNumber}
        </span>
        <span>
          <span className="block text-xl font-semibold tracking-tight">
            {displayContent.title}
          </span>
          {priority ? (
            <span className="mt-2 inline-flex rounded border border-zinc-300 bg-white px-2 py-1 text-xs font-medium text-zinc-500">
              Priority: {priority}
            </span>
          ) : null}
          {displayContent.description ? (
            <span className="mt-2 block max-w-4xl text-sm leading-6 text-zinc-600">
              {displayContent.description}
            </span>
          ) : null}
        </span>
        <span
          className={`inline-flex w-fit rounded border px-3 py-2 text-sm font-medium transition ${
            expanded
              ? "border-zinc-950 bg-zinc-950 text-white"
              : "border-zinc-300 bg-white text-zinc-800"
          }`}
        >
          {expanded ? "Close" : "Details"}
        </span>
      </button>
      {expanded ? (
        <div className="border-t border-zinc-200 bg-white px-5 py-6 sm:px-6">
          <div className="mb-4 flex justify-end">
            <button
              className="rounded border border-zinc-300 bg-white px-3 py-1.5 text-sm font-medium text-zinc-700 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
              onClick={() => setEditingContent((current) => !current)}
              type="button"
            >
              {editingContent ? "Save" : "Edit"}
            </button>
          </div>
          {editingContent ? (
            <ManualIssueEditor
              issue={issue}
              onUpdate={onUpdate}
              sectionOptions={sectionOptions}
            />
          ) : null}
          <ManualIssueExpandedContent issue={issue} />
          <div className="mt-5 border-t border-zinc-100 pt-4">
            {confirmDelete ? (
              <div className="flex flex-wrap items-center gap-2">
                <span className="text-xs text-zinc-500">Delete this added issue?</span>
                <button
                  className="rounded border border-zinc-300 bg-white px-2.5 py-1.5 text-xs font-medium text-zinc-600 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
                  onClick={onDelete}
                  type="button"
                >
                  Delete
                </button>
                <button
                  className="rounded px-2.5 py-1.5 text-xs font-medium text-zinc-500 outline-none transition hover:bg-zinc-50 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
                  onClick={() => setConfirmDelete(false)}
                  type="button"
                >
                  Cancel
                </button>
              </div>
            ) : (
              <button
                className="rounded px-2.5 py-1.5 text-xs font-medium text-zinc-500 outline-none transition hover:bg-zinc-50 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
                onClick={() => setConfirmDelete(true)}
                type="button"
              >
                Delete added issue
              </button>
            )}
          </div>
        </div>
      ) : null}
    </article>
  );
}

function ManualIssueExpandedContent({ issue }: { issue: ManualIssue }) {
  const displayContent = getDisplayedManualIssueContent(issue);
  const trackingFields: IssueTrackingFields = {
    trackingPerson: issue.trackingPerson,
    trackingDate: issue.trackingDate,
    trackingOutcome: issue.trackingOutcome,
  };
  const hasDetail =
    displayContent.discussed.length ||
    displayContent.openSpace.length ||
    getVisibleTrackingFields(trackingFields).length ||
    issue.adminNotes?.trim();

  if (!hasDetail) return null;

  return (
    <div className="grid gap-6 px-0 py-0 lg:grid-cols-[1fr_1fr_0.8fr]">
      {displayContent.discussed.length ? (
        <IssueDetailList title="What was discussed" items={displayContent.discussed} />
      ) : null}
      {displayContent.openSpace.length ? (
        <IssueDetailList
          title="Open questions / solution space"
          items={displayContent.openSpace}
        />
      ) : null}
      <IssueTrackingPanel fields={trackingFields} />
      {issue.adminNotes?.trim() ? (
        <div className="rounded-md border border-zinc-200 bg-[#fbfbf8] p-4">
          <h5 className="text-sm font-semibold">Admin notes</h5>
          <p className="mt-3 whitespace-pre-wrap text-sm leading-6 text-zinc-700">
            {issue.adminNotes.trim()}
          </p>
          <p className="mt-3 text-xs text-zinc-400">
            {formatLastEdited(
              {
                updatedAt: issue.updatedAt,
                editedBy: issue.editedBy,
              },
              issue.createdAt,
            )}
          </p>
        </div>
      ) : null}
    </div>
  );
}

function ManualIssueEditor({
  issue,
  onUpdate,
  sectionOptions,
}: {
  issue: ManualIssue;
  onUpdate: (fields: Partial<ManualIssue>) => void;
  sectionOptions: Array<[ManualSectionId, string]>;
}) {
  const sectionValue = issue.section ?? "unassigned";

  return (
    <section className="mb-5 rounded-md border border-zinc-200 bg-zinc-50 p-4">
      <h5 className="text-sm font-semibold">Working content</h5>
      <div className="mt-4 grid gap-4 md:grid-cols-2">
        <label className="text-sm font-medium">
          Issue name
          <input
            className="mt-2 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
            onChange={(event) => onUpdate({ title: event.target.value })}
            value={issue.title}
          />
        </label>
        <label className="text-sm font-medium">
          Section
          <select
            className="mt-2 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
            onChange={(event) => {
              const value = event.target.value as ManualSectionId;
              onUpdate({ section: value === "unassigned" ? undefined : value });
            }}
            value={sectionValue}
          >
            {sectionOptions.map(([value, label]) => (
              <option key={value} value={value}>
                {label}
              </option>
            ))}
          </select>
        </label>
        <label className="text-sm font-medium md:col-span-2">
          Short description
          <textarea
            className="mt-2 min-h-20 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
            onChange={(event) => onUpdate({ description: event.target.value })}
            value={issue.description ?? ""}
          />
        </label>
        <ManualIssueTextArea
          label="What was discussed"
          onChange={(value) => onUpdate({ discussed: value })}
          value={issue.discussed ?? ""}
        />
        <ManualIssueTextArea
          label="Open questions / solution space"
          onChange={(value) => onUpdate({ openSpace: value })}
          value={issue.openSpace ?? ""}
        />
        <label className="text-sm font-medium">
          Person
          <input
            className="mt-2 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
            onChange={(event) => onUpdate({ trackingPerson: event.target.value })}
            value={issue.trackingPerson ?? ""}
          />
        </label>
        <label className="text-sm font-medium">
          Date
          <input
            className="mt-2 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
            onChange={(event) => onUpdate({ trackingDate: event.target.value })}
            type="date"
            value={issue.trackingDate ?? ""}
          />
        </label>
        <label className="text-sm font-medium md:col-span-2">
          Outcome
          <textarea
            className="mt-2 min-h-20 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
            onChange={(event) => onUpdate({ trackingOutcome: event.target.value })}
            value={issue.trackingOutcome ?? ""}
          />
        </label>
        <label className="text-sm font-medium md:col-span-2">
          Admin notes
          <textarea
            className="mt-2 min-h-20 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
            onChange={(event) => onUpdate({ adminNotes: event.target.value })}
            value={issue.adminNotes ?? ""}
          />
        </label>
      </div>
    </section>
  );
}

function IssueCard({
  issue,
  issueNumber,
  expanded,
  highlighted,
  priority,
  presentationMode = false,
  adminFields,
  contentOverride,
  onUpdateContent,
  onToggle,
}: {
  issue: Issue;
  issueNumber: string;
  expanded: boolean;
  highlighted: boolean;
  priority?: "high" | "medium" | "low";
  presentationMode?: boolean;
  adminFields?: AdminIssueEnrichment;
  contentOverride?: IssueContentOverride;
  onUpdateContent: (field: keyof (IssueContentFields & IssueTrackingFields), value: string) => void;
  onToggle: () => void;
}) {
  const [editingContent, setEditingContent] = useState(false);
  const displayContent = getDisplayedIssueContent(issue, contentOverride);
  const editedContentLabels = getEditedContentLabels(contentOverride);
  const trackingFields: IssueTrackingFields = {
    trackingPerson: contentOverride?.trackingPerson,
    trackingDate: contentOverride?.trackingDate,
    trackingOutcome: contentOverride?.trackingOutcome,
  };
  const visibleAdminFields = enrichmentLabels
    .map(([field]) => [field, adminFields?.[field]] as const)
    .filter(([, value]) => value?.trim());

  return (
    <article
      className={`rounded-md border bg-[#fbfbf8] shadow-sm transition ${
        highlighted
          ? "border-amber-400 shadow-md ring-2 ring-amber-200"
          :
        expanded
          ? "border-zinc-400 shadow-md"
          : "border-zinc-200 hover:border-zinc-300 hover:shadow-md"
      }`}
      id={getIssueAnchorId(issue)}
    >
      <button
        aria-expanded={expanded}
        className="grid w-full gap-4 p-5 text-left outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-zinc-900 sm:grid-cols-[4.5rem_1fr_auto] sm:items-start sm:p-6"
        onClick={onToggle}
        type="button"
      >
        <span className="flex h-12 w-12 items-center justify-center rounded border border-zinc-300 bg-white text-sm font-semibold text-zinc-500">
          {issueNumber}
        </span>
        <span>
          <span className="block text-xl font-semibold tracking-tight">
            {displayContent.title}
          </span>
          {priority ? (
            <span className="mt-2 inline-flex rounded border border-zinc-300 bg-white px-2 py-1 text-xs font-medium text-zinc-500">
              Priority: {priority}
            </span>
          ) : null}
          <span className="mt-2 block max-w-4xl text-sm leading-6 text-zinc-600">
            {displayContent.description}
          </span>
        </span>
        {!presentationMode ? (
          <span
            className={`inline-flex w-fit rounded border px-3 py-2 text-sm font-medium transition ${
              expanded
                ? "border-zinc-950 bg-zinc-950 text-white"
                : "border-zinc-300 bg-white text-zinc-800"
            }`}
          >
            {expanded ? "Close" : "Details"}
          </span>
        ) : null}
      </button>

      {expanded ? (
        <div className="border-t border-zinc-200 bg-white px-5 py-6 sm:px-6">
          {!presentationMode ? (
            <>
              <div className="mb-4 flex justify-end">
                <button
                  className="rounded border border-zinc-300 bg-white px-3 py-1.5 text-sm font-medium text-zinc-700 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900"
                  onClick={() => setEditingContent((current) => !current)}
                  type="button"
                >
                  {editingContent ? "Save" : "Edit"}
                </button>
              </div>
              {editingContent ? (
                <IssueContentEditor
                  contentOverride={contentOverride}
                  issue={issue}
                  onUpdate={onUpdateContent}
                />
              ) : null}
              {editedContentLabels.length ? (
                <p className="mb-4 text-xs text-zinc-400">
                  Edited from seeded baseline: {editedContentLabels.join(", ")}
                </p>
              ) : null}
            </>
          ) : null}
          <div className="grid gap-6 lg:grid-cols-[1fr_1fr_0.8fr]">
            <IssueDetailList
              edited={Boolean(contentOverride?.discussed?.trim())}
              title="What was discussed"
              items={displayContent.discussed}
            />
            <IssueDetailList
              edited={Boolean(contentOverride?.openSpace?.trim())}
              title="Open questions / solution space"
              items={displayContent.openSpace}
            />
            <IssueTrackingPanel fields={trackingFields} />
            {visibleAdminFields.length ? (
              <div className="rounded-md border border-zinc-200 bg-[#fbfbf8] p-4">
              <h5 className="text-sm font-semibold">
                {presentationMode ? "Admin notes" : "Admin notes"}
              </h5>
              <div className="mt-3 space-y-3">
                {visibleAdminFields.map(([field, value]) => (
                  <div className="rounded border border-zinc-200 bg-white p-3" key={field}>
                    <p className="text-xs font-semibold uppercase tracking-[0.12em] text-zinc-500">
                      {labelForAdminField(field)}
                    </p>
                    <p className="mt-1 whitespace-pre-wrap text-sm leading-6 text-zinc-700">
                      {value}
                    </p>
                    {formatLastEdited(adminFields?.metadata?.[field]) ? (
                      <p className="mt-2 text-xs text-zinc-400">
                        {formatLastEdited(adminFields?.metadata?.[field])}
                      </p>
                    ) : null}
                  </div>
                ))}
              </div>
            </div>
            ) : null}
          </div>
        </div>
      ) : null}
    </article>
  );
}

function AdminFieldGroup({
  fields,
  title,
  enrichment,
  issueId,
  onUpdate,
}: {
  fields: Array<[keyof AdminFields, string, "input" | "textarea"]>;
  title: string;
  enrichment: Record<string, AdminIssueEnrichment>;
  issueId: string;
  onUpdate: (issueId: string, field: keyof AdminFields, value: string) => void;
}) {
  return (
    <section className="rounded-md border border-zinc-200 bg-zinc-50 p-4">
      <h3 className="text-sm font-semibold">{title}</h3>
      <div className="mt-4 grid gap-4 md:grid-cols-2">
        {fields.map(([field, label, control]) => {
          const value = enrichment[issueId]?.[field] ?? "";
          return (
            <label className="text-sm font-medium" key={field}>
              {label}
              {control === "textarea" ? (
                <textarea
                  className="mt-2 min-h-24 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) => onUpdate(issueId, field, event.target.value)}
                  value={value}
                />
              ) : (
                <input
                  className="mt-2 w-full rounded border border-zinc-200 bg-white p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  onChange={(event) => onUpdate(issueId, field, event.target.value)}
                  value={value}
                />
              )}
            </label>
          );
        })}
      </div>
    </section>
  );
}

function IssueContentEditor({
  issue,
  contentOverride,
  onUpdate,
}: {
  issue: Issue;
  contentOverride?: IssueContentOverride;
  onUpdate: (field: keyof (IssueContentFields & IssueTrackingFields), value: string) => void;
}) {
  const seededContent = getSeededIssueContent(issue);

  return (
    <section className="mb-5 rounded-md border border-zinc-200 bg-zinc-50 p-4">
      <h5 className="text-sm font-semibold">Working content</h5>
      <div className="mt-4 grid gap-4 md:grid-cols-2">
        {contentFieldLabels.map(([field, label, control]) => {
          const overrideValue = contentOverride?.[field] ?? "";
          const value = overrideValue || seededContent[field];
          const edited = Boolean(overrideValue.trim());
          const baseline = seededContent[field];

          return (
            <div className="rounded border border-zinc-200 bg-white p-3" key={field}>
              <div className="flex flex-wrap items-center justify-between gap-2">
                <label className="text-sm font-medium" htmlFor={`${issue.id}-${field}`}>
                  {label}
                </label>
                {edited ? (
                  <span className="text-xs text-zinc-400">Edited</span>
                ) : null}
              </div>
              {control === "textarea" ? (
                <textarea
                  className="mt-2 min-h-24 w-full rounded border border-zinc-200 bg-zinc-50 p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  id={`${issue.id}-${field}`}
                  onChange={(event) => onUpdate(field, event.target.value)}
                  value={value}
                />
              ) : (
                <input
                  className="mt-2 w-full rounded border border-zinc-200 bg-zinc-50 p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                  id={`${issue.id}-${field}`}
                  onChange={(event) => onUpdate(field, event.target.value)}
                  value={value}
                />
              )}
              <details className="mt-2 text-xs text-zinc-500">
                <summary className="cursor-pointer font-medium text-zinc-500">
                  View seeded baseline
                </summary>
                <p className="mt-2 whitespace-pre-wrap rounded border border-zinc-200 bg-zinc-50 p-2 leading-5">
                  {baseline}
                </p>
              </details>
              {edited ? (
                <button
                  className="mt-2 rounded border border-zinc-300 bg-white px-2.5 py-1.5 text-xs font-medium text-zinc-600 outline-none transition hover:border-zinc-500 hover:text-zinc-950 focus-visible:ring-2 focus-visible:ring-zinc-900 focus-visible:ring-offset-2"
                  onClick={() => onUpdate(field, "")}
                  type="button"
                >
                  Revert to seeded baseline
                </button>
              ) : null}
            </div>
          );
        })}
        <div className="rounded border border-zinc-200 bg-white p-3 md:col-span-2">
          <p className="text-sm font-medium">Tracking</p>
          <div className="mt-3 grid gap-4 md:grid-cols-2">
            {trackingFieldLabels.map(([field, label, control]) => {
              const value = contentOverride?.[field] ?? "";
              return (
                <label
                  className={`text-sm font-medium ${control === "textarea" ? "md:col-span-2" : ""}`}
                  key={field}
                >
                  {label}
                  {control === "textarea" ? (
                    <textarea
                      className="mt-2 min-h-20 w-full rounded border border-zinc-200 bg-zinc-50 p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                      onChange={(event) => onUpdate(field, event.target.value)}
                      value={value}
                    />
                  ) : (
                    <input
                      className="mt-2 w-full rounded border border-zinc-200 bg-zinc-50 p-3 text-sm font-normal outline-none transition focus:border-zinc-500 focus:ring-2 focus:ring-zinc-200"
                      onChange={(event) => onUpdate(field, event.target.value)}
                      type={control === "date" ? "date" : "text"}
                      value={value}
                    />
                  )}
                </label>
              );
            })}
          </div>
        </div>
      </div>
    </section>
  );
}

function IssueTrackingPanel({ fields }: { fields?: IssueTrackingFields }) {
  const visibleFields = getVisibleTrackingFields(fields);
  if (!visibleFields.length) return null;

  return (
    <div className="rounded-md border border-zinc-200 bg-[#fbfbf8] p-4">
      <h5 className="text-sm font-semibold">Tracking</h5>
      <div className="mt-3 space-y-3">
        {visibleFields.map(([label, value]) => (
          <div className="rounded border border-zinc-200 bg-white p-3" key={label}>
            <p className="text-xs font-semibold uppercase tracking-[0.12em] text-zinc-500">
              {label}
            </p>
            <p className="mt-1 whitespace-pre-wrap text-sm leading-6 text-zinc-700">
              {value}
            </p>
          </div>
        ))}
      </div>
    </div>
  );
}

function IssueDetailList({
  title,
  items,
  edited = false,
}: {
  title: string;
  items: string[];
  edited?: boolean;
}) {
  return (
    <div>
      <div className="flex flex-wrap items-center gap-2">
        <h5 className="text-sm font-semibold">{title}</h5>
        {edited ? <span className="text-xs text-zinc-400">Edited</span> : null}
      </div>
      <ul className="mt-3 space-y-2 text-sm leading-6 text-zinc-700">
        {items.map((item) => (
          <li className="flex gap-2" key={item}>
            <span className="mt-2 h-1.5 w-1.5 shrink-0 rounded-full bg-zinc-400" />
            <span>{item}</span>
          </li>
        ))}
      </ul>
    </div>
  );
}

function labelForAdminField(field: keyof AdminFields) {
  return enrichmentLabels.find(([candidate]) => candidate === field)?.[1] ?? field;
}
