export type Mode = "pro" | "kid";

type Copy = { pro: string; kid: string };

export const sections: Record<string, { title: string; lead: Copy }> = {
  bridge: {
    title: "From reported to real EBITDA",
    lead: {
      pro: "Swara's EBITDA KPI is profit before tax plus depreciation and finance costs, so it includes all other income. Each step below removes an item that is non-operating, non-recurring or not yet backed by cash. Flip a switch to apply your own judgement.",
      kid: "Imagine a lemonade stand that says it made ₹100. Some of that came from selling lemonade, and some came from gifts, pocket money and renting out the table. Each step takes away one of those extras. Flip the switches to decide for yourself.",
    },
  },
  valuation: {
    title: "What an IPO investor pays",
    lead: {
      pro: "Multiples at the IPO price on FY26 numbers. The fresh issue adds shares and cash; the offer for sale only changes who owns the shares. The adjusted column uses your switches above.",
      kid: "The price tag of the whole stand, divided by what it earns. If the earnings shrink once you remove the extras, the same price tag looks much more expensive.",
    },
  },
  cash: {
    title: "Profit vs cash",
    lead: {
      pro: "Operating cash flow after tax and working capital, against EBITDA. Capex and grant receipts sit in investing cash flow, so free cash flow is shown before and after grants.",
      kid: "Profit is what the notebook says you earned. Cash is the coins actually in the jar. When the jar stays empty while the notebook says you're rich, something is stuck along the way.",
    },
  },
  customers: {
    title: "Who buys the diapers",
    lead: {
      pro: "Brainbees (FirstCry's parent) owns Swara and is also its largest customer. Related-party sales need arm's-length pricing evidence, and the unrelated book shows whether growth stands on its own.",
      kid: "Swara's biggest customer is its own parent. That's like your uncle buying a quarter of your lemonade. Nice, but would strangers pay the same price?",
    },
  },
  debt: {
    title: "What Swara really owes",
    lead: {
      pro: "Reported net debt follows Note 44: borrowings less cash and bank balances. Debt-like items are obligations a buyer would deduct from equity value even though they aren't called borrowings.",
      kid: "Not just the loan from the bank, but also the IOUs: bills for machines not yet paid, money owed to workers, and a customs promise that could cost money if it isn't kept.",
    },
  },
  flags: {
    title: "Red flags",
    lead: {
      pro: "Fourteen rules run on FY26 numbers. Red means dig deeper and ask management, not wrongdoing. Thresholds are judgement calls and can be changed in the Excel databook.",
      kid: "Warning lights on a car dashboard. A red light doesn't mean the car is broken. It means stop and look.",
    },
  },
  statements: {
    title: "The statements, as filed",
    lead: {
      pro: "Restated consolidated statements extracted from the final prospectus (RHP, 26 Nov 2026) by the Python extractor, with the PDF page for every line. Rs crore; FY = year to 31 March.",
      kid: "The original report cards, copied straight from the 510-page document, with the page number so anyone can check.",
    },
  },
  quarter: {
    title: "The latest quarter",
    lead: {
      pro: "The final prospectus added April to June 2026. Compare ratios, not amounts, because it is one quarter against a full year.",
      kid: "The newest report card, for just three months. It shows whether the patterns got better or worse.",
    },
  },
  concepts: {
    title: "The ideas behind it",
    lead: {
      pro: "The core concepts the teardown uses, in the order a deal team meets them.",
      kid: "The big ideas, explained like you'd explain them to a friend.",
    },
  },
};

export const concepts: { term: string; pro: string; kid: string }[] = [
  {
    term: "The three statements",
    pro: "The P&L shows profit over a period, the balance sheet shows what is owned and owed at a date, and the cash flow bridges profit to the change in cash.",
    kid: "A report card for the year, a photo of your piggy bank today, and a diary of every coin in and out.",
  },
  {
    term: "Quality of earnings",
    pro: "How much of reported profit is recurring, operating and cash-backed. Buyers pay a multiple of it, so every rupee of non-repeatable profit is overpaid many times.",
    kid: "Checking how much of the ₹100 your stand says it made will really happen again next year.",
  },
  {
    term: "EBITDA",
    pro: "Earnings before interest, tax, depreciation and amortisation. A proxy for operating cash profit that ignores how the business is financed.",
    kid: "What the stand earns from selling lemonade, before paying the bank, the taxman, or for the table wearing out.",
  },
  {
    term: "Adjusted EBITDA",
    pro: "Reported EBITDA after removing one-offs, non-operating income and accounting effects, each supported by evidence and a page reference.",
    kid: "Taking away the birthday money to see what a normal day of selling looks like.",
  },
  {
    term: "Related-party transactions",
    pro: "Dealings with owners, directors and their companies. They may not be at market prices, and they can stop when ownership changes.",
    kid: "When your uncle is your biggest customer, you have to ask if strangers would pay the same.",
  },
  {
    term: "Working capital",
    pro: "Receivables plus inventory minus payables: cash tied up in running the business. Rising days mean cash trapped in the cycle.",
    kid: "Lemons in the fridge and money friends still owe you. You can't spend it yet.",
  },
  {
    term: "Net debt and debt-like items",
    pro: "Borrowings minus cash, plus obligations that behave like debt (leases, unpaid capex, employee dues, contingent duty).",
    kid: "Not only the loan from mum, but every IOU you'd have to pay back.",
  },
  {
    term: "Enterprise value and multiples",
    pro: "EV is equity value plus net debt: the price of the whole business. EV/EBITDA and P/E compare that price with what it earns.",
    kid: "The price of the whole stand, including its debts, divided by what it earns in a year.",
  },
];

export const questions: string[] = [
  "Of the ₹38 Cr FY26 grant income, how much was received in cash? ₹14 Cr of MPIDC grant was booked with nothing received by March; ₹8.5 Cr arrived by June. When does the rest come?",
  "Other income was 56% of profit before tax in April to June 2026, up from 40% in FY26. What does operating margin look like once grants taper?",
  "How are prices to Brainbees set? Please share the supply agreement and a price comparison with unrelated customers.",
  "Why did sales to M/s K.A. Enterprises, a director's firm, jump from ₹8.6 Cr to ₹31.4 Cr in FY26?",
  "Why did pay for Udit Alok Birla, a director's relative, rise from ₹1.1 Cr to ₹4.8 Cr?",
  "How will a ₹447 Cr export obligation be met when exports are ₹17.5 Cr a year? ₹99.7 Cr of duty and interest is at stake.",
  "Between the draft and final prospectus, FY26 operating cash flow moved from ₹18.5 Cr to ₹74.9 Cr because capital advances were reclassified. Why, and who approved it?",
  "Will the ₹95 Cr of Brainbees loans be repaid from IPO proceeds?",
];
