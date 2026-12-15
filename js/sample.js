// A made-up Dubai office-supplies trader, 2025. Every name is invented.
const pick = (rnd, list) => list[Math.floor(rnd() * list.length)];
const CUSTOMERS = ['Al Noor Trading', 'Desert Rose Interiors', 'Blue Harbour Cafe', 'Falcon Logistics', 'Palm Grove Clinic', 'Silver Dune Realty', 'Oasis Print Hub', 'Marina Tech Services', 'Golden Sands School', 'Creek Side Pharmacy', 'Saffron Kitchen', 'Atlas Freight', 'Cedar Accounting', 'Pearl Coast Hotel', 'Nomad Fitness', 'Horizon Legal', 'Zenith Labs', 'Lotus Dental', 'Coral Bay Motors', 'Summit Engineering'];
const REGIONS = [['Dubai', 0.42], ['Abu Dhabi', 0.24], ['Sharjah', 0.18], ['Ajman', 0.09], ['Ras Al Khaimah', 0.07]];
const CATALOGUE = { Electronics: [['Laptop', 3200], ['Monitor', 780], ['Printer', 1150], ['Router', 340]], Furniture: [['Office Chair', 690], ['Desk', 1250], ['Filing Cabinet', 540]], Stationery: [['Copy Paper Box', 95], ['Toner Cartridge', 260], ['Notebook Pack', 45]], Cleaning: [['Floor Cleaner', 38], ['Hand Soap Case', 64]] };
const STAFF = ['Hana', 'Ravi', 'Omar', 'Leila', 'Jose', 'Mei'];

export const SAMPLE_HEAD = ['Order Date', 'Order ID', 'Customer', 'Region', 'Category', 'Product', 'Salesperson', 'Units', 'Unit Price', 'Revenue', 'Cost', 'Profit', 'Payment Status'];

/** Rows of values (dates as UTC Date objects) with the headings first. Same rows every time. */
export function sampleRows(count = 1200) {
  let s = 20250101; const rnd = () => { s = (s * 1103515245 + 12345) % 2147483648; return s / 2147483648; };
  const out = [SAMPLE_HEAD], start = Date.UTC(2025, 0, 1);
  const days = Array.from({ length: count }, () => Math.floor(rnd() * 365)).sort((a, b) => a - b);
  days.forEach((d, i) => {
    let r = rnd(), region = REGIONS[0][0]; for (const [name, w] of REGIONS) { if (r < w) { region = name; break; } r -= w; }
    const category = pick(rnd, Object.keys(CATALOGUE)), [product, base] = pick(rnd, CATALOGUE[category]);
    const units = category === 'Electronics' || category === 'Furniture' ? 1 + Math.floor(rnd() * 6) : 2 + Math.floor(rnd() * 30);
    const price = Math.round(base * (0.9 + rnd() * 0.2)), revenue = units * price, cost = Math.round(revenue * (0.58 + rnd() * 0.2));
    const pay = rnd(), status = pay < 0.72 ? 'Paid' : pay < 0.88 ? 'Unpaid' : 'Part paid';
    out.push([new Date(start + d * 86400000), `SO-${String(10001 + i)}`, pick(rnd, CUSTOMERS), region, category, product, pick(rnd, STAFF), units, price, revenue, cost, revenue - cost, status]);
  });
  return out;
}
