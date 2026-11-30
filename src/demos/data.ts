/**
 * Deterministic, realistic demo data (seeded PRNG). Same seed → same workbook bytes, so demo
 * templates are reproducible. All e-mail addresses use the reserved example.com domain.
 */

export type Rand = () => number;

/** mulberry32: small, fast, good enough for demo data. */
export function rng(seed: number): Rand {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export const pick = <T>(r: Rand, items: readonly T[]): T => items[Math.floor(r() * items.length)] as T;
export const int = (r: Rand, min: number, max: number): number => min + Math.floor(r() * (max - min + 1));
export const money = (r: Rand, min: number, max: number): number => Math.round((min + r() * (max - min)) * 100) / 100;
const pad = (n: number, w: number): string => String(n).padStart(w, '0');
const DAY = 86_400_000;

/** UTC date between two ISO dates (inclusive), at midnight. */
export function dateBetween(r: Rand, from: string, to: string): Date {
  const a = Date.parse(`${from}T00:00:00Z`);
  const b = Date.parse(`${to}T00:00:00Z`);
  return new Date(a + Math.floor(r() * ((b - a) / DAY + 1)) * DAY);
}

export const FIRST_NAMES = [
  'Olivia', 'Liam', 'Emma', 'Noah', 'Ava', 'Mateo', 'Sophia', 'Lucas', 'Isabella', 'Ethan', 'Mia', 'Arjun', 'Priya',
  'Hiroshi', 'Yuki', 'Chen', 'Mei', 'Fatima', 'Omar', 'Amara', 'Kwame', 'Sofia', 'Diego', 'Elena', 'Ivan', 'Anya',
  'Lars', 'Ingrid', 'Pierre', 'Camille', 'Giulia', 'Marco', 'Aisha', 'Tariq', 'Zara', 'Daniel', 'Grace', 'Samuel',
  'Chloe', 'Rahul', 'Ananya', 'Jonas', 'Freya', 'Leila', 'Malik', 'Nina', 'Oscar', 'Ruby', 'Theo', 'Vera',
] as const;

export const LAST_NAMES = [
  'Smith', 'Johnson', 'Garcia', 'Martinez', 'Brown', 'Patel', 'Shah', 'Kim', 'Nguyen', 'Chen', 'Wang', 'Tanaka',
  'Sato', 'Müller', 'Schmidt', 'Rossi', 'Bianchi', 'Dubois', 'Martin', 'Silva', 'Santos', 'Kowalski', 'Novak',
  'Ivanova', 'Andersson', 'Nielsen', 'Okafor', 'Mensah', 'Haddad', 'Khan', 'Ali', "O'Brien", 'Murphy', 'Walker',
  'Lee', 'Lopez', 'Gonzalez', 'Reyes', 'Cohen', 'Levi',
] as const;

export const CITIES = [
  ['New York', 'United States'], ['Chicago', 'United States'], ['Austin', 'United States'], ['Toronto', 'Canada'],
  ['Vancouver', 'Canada'], ['London', 'United Kingdom'], ['Manchester', 'United Kingdom'], ['Berlin', 'Germany'],
  ['Munich', 'Germany'], ['Paris', 'France'], ['Lyon', 'France'], ['Madrid', 'Spain'], ['Milan', 'Italy'],
  ['Amsterdam', 'Netherlands'], ['Stockholm', 'Sweden'], ['Mumbai', 'India'], ['Bengaluru', 'India'],
  ['Ahmedabad', 'India'], ['Singapore', 'Singapore'], ['Tokyo', 'Japan'], ['Sydney', 'Australia'],
  ['São Paulo', 'Brazil'], ['Mexico City', 'Mexico'], ['Dubai', 'United Arab Emirates'], ['Cape Town', 'South Africa'],
] as const;

export const REGIONS = ['North America', 'Europe', 'Asia Pacific', 'Latin America', 'Middle East & Africa'] as const;
export const DEPARTMENTS = ['Engineering', 'Sales', 'Marketing', 'Finance', 'Operations', 'Support', 'People', 'Product'] as const;
const TITLES: Record<(typeof DEPARTMENTS)[number], readonly string[]> = {
  Engineering: ['Software Engineer', 'Senior Engineer', 'Staff Engineer', 'QA Engineer', 'Engineering Manager'],
  Sales: ['Account Executive', 'Sales Development Rep', 'Account Manager', 'Sales Director'],
  Marketing: ['Content Strategist', 'Growth Marketer', 'Brand Designer', 'Marketing Manager'],
  Finance: ['Financial Analyst', 'Accountant', 'Controller', 'FP&A Manager'],
  Operations: ['Operations Analyst', 'Logistics Coordinator', 'Operations Manager'],
  Support: ['Support Specialist', 'Support Engineer', 'Support Lead'],
  People: ['Recruiter', 'HR Generalist', 'People Partner'],
  Product: ['Product Manager', 'Product Designer', 'UX Researcher', 'Head of Product'],
};
const BASE_SALARY: Record<(typeof DEPARTMENTS)[number], number> = {
  Engineering: 118_000, Sales: 82_000, Marketing: 78_000, Finance: 88_000, Operations: 70_000, Support: 58_000, People: 72_000, Product: 112_000,
};

export const CATEGORIES = ['Electronics', 'Office Supplies', 'Furniture', 'Software', 'Accessories', 'Networking', 'Storage'] as const;
const PRODUCT_WORDS: Record<(typeof CATEGORIES)[number], readonly string[]> = {
  Electronics: ['27" 4K Monitor', 'Noise-Cancelling Headphones', 'USB-C Dock', 'Webcam 1080p', 'Portable SSD 1TB', 'Smart Speaker'],
  'Office Supplies': ['A4 Copy Paper (5 reams)', 'Gel Pens (12 pack)', 'Sticky Notes Set', 'Desk Organizer', 'Label Printer Tape'],
  Furniture: ['Ergonomic Chair', 'Standing Desk', 'Monitor Arm', 'Filing Cabinet', 'Bookshelf', 'Footrest'],
  Software: ['Antivirus (1 yr)', 'Office Suite License', 'Design Tool Seat', 'Backup Service (1 yr)', 'Password Manager Seat'],
  Accessories: ['Wireless Mouse', 'Mechanical Keyboard', 'Laptop Sleeve 14"', 'HDMI Cable 2m', 'Phone Stand'],
  Networking: ['Wi-Fi 6 Router', '8-Port Switch', 'Mesh Access Point', 'Cat6 Cable 10m', 'Network Tester'],
  Storage: ['NAS 4-Bay', 'External HDD 4TB', 'microSD 256GB', 'USB Flash Drive 128GB'],
};
export const SUPPLIERS = ['Northwind Traders', 'Contoso Supply', 'Fabrikam Inc.', 'Tailspin Distribution', 'Adventure Works', 'Wide World Importers'] as const;
export const PAYMENT_METHODS = ['Credit card', 'Bank transfer', 'PayPal', 'Invoice (Net 30)', 'Debit card'] as const;
export const ORDER_STATUS = ['Delivered', 'Delivered', 'Delivered', 'Shipped', 'Processing', 'Cancelled', 'Returned'] as const;
export const EXPENSE_CATEGORIES = ['Travel', 'Meals', 'Software', 'Office', 'Marketing', 'Training', 'Equipment', 'Utilities'] as const;
const VENDORS: Record<(typeof EXPENSE_CATEGORIES)[number], readonly string[]> = {
  Travel: ['SkyHigh Airlines', 'Metro Rail', 'CityCab', 'Harbor Hotel'],
  Meals: ['Green Bowl Café', 'Bistro 21', 'Sushi Place', 'Corner Deli'],
  Software: ['CloudStack', 'DevTools Pro', 'Analytics Hub'],
  Office: ['Paper & Co', 'Office Depot Plus', 'CleanCo Services'],
  Marketing: ['AdReach', 'PrintWorks', 'Event Partners'],
  Training: ['LearnFast Academy', 'Conference Org', 'Udemy Business'],
  Equipment: ['TechMart', 'Hardware Hub'],
  Utilities: ['City Power', 'FiberNet ISP', 'Water Board'],
};

export interface Customer {
  readonly id: string;
  readonly name: string;
  readonly email: string;
  readonly phone: string;
  readonly city: string;
  readonly country: string;
  readonly segment: 'Enterprise' | 'SMB' | 'Consumer';
  readonly joined: Date;
  readonly status: 'Active' | 'Inactive' | 'Prospect';
  readonly lifetimeValue: number;
}

function personName(r: Rand): [string, string] {
  return [pick(r, FIRST_NAMES), pick(r, LAST_NAMES)];
}

function emailFor(first: string, last: string, n: number): string {
  const clean = (s: string): string => s.normalize('NFD').replace(/[^A-Za-z]/g, '').toLowerCase();
  return `${clean(first)}.${clean(last)}${n % 7 === 0 ? n : ''}@example.com`;
}

export function customers(n: number, seed = 1): Customer[] {
  const r = rng(seed);
  return Array.from({ length: n }, (_, i) => {
    const [first, last] = personName(r);
    const [city, country] = pick(r, CITIES);
    const segment = pick(r, ['Enterprise', 'SMB', 'SMB', 'Consumer', 'Consumer'] as const);
    return {
      id: `CUS-${pad(i + 1, 5)}`,
      name: `${first} ${last}`,
      email: emailFor(first, last, i + 1),
      phone: `+1 555 ${pad(int(r, 100, 999), 3)} ${pad(int(r, 0, 9999), 4)}`,
      city,
      country,
      segment,
      joined: dateBetween(r, '2021-01-01', '2026-10-31'),
      status: pick(r, ['Active', 'Active', 'Active', 'Inactive', 'Prospect'] as const),
      lifetimeValue: segment === 'Enterprise' ? money(r, 20_000, 250_000) : segment === 'SMB' ? money(r, 2_000, 40_000) : money(r, 50, 3_000),
    };
  });
}

export interface Employee {
  readonly id: string;
  readonly name: string;
  readonly email: string;
  readonly department: (typeof DEPARTMENTS)[number];
  readonly title: string;
  readonly hireDate: Date;
  readonly salary: number;
  readonly rating: number;
  readonly remote: boolean;
  readonly city: string;
}

export function employees(n: number, seed = 2): Employee[] {
  const r = rng(seed);
  return Array.from({ length: n }, (_, i) => {
    const [first, last] = personName(r);
    const department = pick(r, DEPARTMENTS);
    const title = pick(r, TITLES[department]);
    const senior = /Senior|Staff|Manager|Director|Head|Lead|Controller/.test(title) ? 1.35 : 1;
    return {
      id: `EMP-${pad(i + 1001, 5)}`,
      name: `${first} ${last}`,
      email: emailFor(first, last, i + 1),
      department,
      title,
      hireDate: dateBetween(r, '2015-03-01', '2026-09-30'),
      salary: Math.round((BASE_SALARY[department] * senior * (0.85 + r() * 0.35)) / 100) * 100,
      rating: Math.round((2.5 + r() * 2.5) * 10) / 10,
      remote: r() < 0.38,
      city: pick(r, CITIES)[0],
    };
  });
}

export interface Product {
  readonly sku: string;
  readonly name: string;
  readonly category: (typeof CATEGORIES)[number];
  readonly price: number;
  readonly cost: number;
  readonly stock: number;
  readonly reorderLevel: number;
  readonly supplier: string;
}

export function products(n: number, seed = 3): Product[] {
  const r = rng(seed);
  return Array.from({ length: n }, (_, i) => {
    const category = pick(r, CATEGORIES);
    const price = category === 'Furniture' ? money(r, 89, 899) : category === 'Office Supplies' ? money(r, 3, 45) : money(r, 9, 499);
    return {
      sku: `${category.slice(0, 3).toUpperCase()}-${pad(i + 1, 4)}`,
      name: `${pick(r, PRODUCT_WORDS[category])}${i >= 30 ? ` v${(i % 5) + 1}` : ''}`,
      category,
      price,
      cost: Math.round(price * (0.45 + r() * 0.3) * 100) / 100,
      stock: int(r, 0, 600),
      reorderLevel: int(r, 20, 120),
      supplier: pick(r, SUPPLIERS),
    };
  });
}

export interface Order {
  readonly id: string;
  readonly date: Date;
  readonly customer: string;
  readonly region: (typeof REGIONS)[number];
  readonly sku: string;
  readonly product: string;
  readonly category: string;
  readonly quantity: number;
  readonly unitPrice: number;
  readonly discount: number;
  readonly status: string;
  readonly payment: string;
}

/** Streams orders without materialising arrays (used by the huge templates). */
export function* orderStream(n: number, seed = 4): Generator<Order> {
  const r = rng(seed);
  const cat = products(80, seed + 1);
  for (let i = 0; i < n; i++) {
    const p = pick(r, cat);
    const [first, last] = personName(r);
    yield {
      id: `SO-${pad(100_000 + i, 7)}`,
      date: dateBetween(r, '2024-01-01', '2026-11-20'),
      customer: `${first} ${last}`,
      region: pick(r, REGIONS),
      sku: p.sku,
      product: p.name,
      category: p.category,
      quantity: int(r, 1, 25),
      unitPrice: p.price,
      discount: pick(r, [0, 0, 0, 0.05, 0.1, 0.15]),
      status: pick(r, ORDER_STATUS),
      payment: pick(r, PAYMENT_METHODS),
    };
  }
}

export const orders = (n: number, seed = 4): Order[] => [...orderStream(n, seed)];

export interface Expense {
  readonly date: Date;
  readonly category: (typeof EXPENSE_CATEGORIES)[number];
  readonly vendor: string;
  readonly description: string;
  readonly amount: number;
  readonly employee: string;
  readonly approved: boolean;
}

export function expenses(n: number, seed = 5): Expense[] {
  const r = rng(seed);
  const staff = employees(40, seed + 1);
  return Array.from({ length: n }, () => {
    const category = pick(r, EXPENSE_CATEGORIES);
    const vendor = pick(r, VENDORS[category]);
    const amount = category === 'Equipment' || category === 'Travel' ? money(r, 80, 2400) : money(r, 8, 450);
    return {
      date: dateBetween(r, '2026-01-01', '2026-10-31'),
      category,
      vendor,
      description: `${category} — ${vendor}`,
      amount,
      employee: pick(r, staff).name,
      approved: r() < 0.86,
    };
  });
}

export interface MonthMetrics {
  readonly month: Date;
  readonly revenue: number;
  readonly cost: number;
  readonly marketing: number;
  readonly newCustomers: number;
  readonly churned: number;
}

export function monthlyMetrics(fromYear: number, years: number, seed = 6): MonthMetrics[] {
  const r = rng(seed);
  const out: MonthMetrics[] = [];
  let base = 410_000;
  for (let y = 0; y < years; y++) {
    for (let m = 0; m < 12; m++) {
      const season = 1 + 0.12 * Math.sin(((m - 2) / 12) * 2 * Math.PI) + (m === 10 || m === 11 ? 0.18 : 0);
      base *= 1.008 + r() * 0.012;
      const revenue = Math.round(base * season * (0.95 + r() * 0.1));
      out.push({
        month: new Date(Date.UTC(fromYear + y, m, 1)),
        revenue,
        cost: Math.round(revenue * (0.52 + r() * 0.08)),
        marketing: Math.round(revenue * (0.07 + r() * 0.04)),
        newCustomers: int(r, 120, 420),
        churned: int(r, 20, 140),
      });
    }
  }
  return out;
}

export const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'] as const;
