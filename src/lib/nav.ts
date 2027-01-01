export type NavItem = {
  href: string;
  label: string;
  available: boolean;
};

export const NAV: { group: string; items: NavItem[] }[] = [
  {
    group: "Overview",
    items: [{ href: "/", label: "Executive Dashboard", available: true }],
  },
  {
    group: "Planning",
    items: [
      { href: "/sales", label: "Sales Plan", available: true },
      { href: "/production", label: "Production Plan", available: true },
      { href: "/workforce", label: "Workforce Plan", available: true },
      { href: "/procurement", label: "Procurement Plan", available: true },
      { href: "/opex", label: "OPEX Plan", available: true },
      { href: "/finance", label: "Finance Inputs", available: true },
    ],
  },
  {
    group: "Master Data",
    items: [
      { href: "/products", label: "Products and SKUs", available: true },
      { href: "/recipes", label: "Recipes and Ingredients", available: true },
      { href: "/labour", label: "Labour and Operating Costs", available: true },
      { href: "/suppliers", label: "Suppliers and Sales Channels", available: true },
    ],
  },
  {
    group: "Financial Analysis",
    items: [
      { href: "/economics", label: "Product Economics", available: true },
      { href: "/channels", label: "Channel and Activity Profitability", available: true },
      { href: "/scenarios", label: "Scenario Simulator", available: true },
      { href: "/funding", label: "Funding Analysis", available: true },
      { href: "/statements", label: "Financial Statements", available: true },
    ],
  },
  {
    group: "Settings",
    items: [
      { href: "/assumptions", label: "Assumptions", available: true },
      { href: "/import-export", label: "Import / Export", available: true },
      { href: "/checks", label: "Model Checks", available: true },
    ],
  },
];
