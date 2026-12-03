import { MasterItem } from '../types/inventory';

type SeedDef = [string, string, number, string, number, number, number, string?];

const RAW_SEED: SeedDef[] = [
  // Exact 28 items matching Laporan Stok 2026-12-01 reference
  ['Mie & Kwetiaw', 'Kwetiaw lebar', 1, 'kg', 15, 0, 0, 'pcs'],
  ['Mie & Kwetiaw', 'Kwetiaw beras', 1, 'kg', 23, 0, 0, 'pcs'],
  ['Mie & Kwetiaw', 'Mie hokkian', 1, 'kg', 25, 0, 0, 'pcs'],
  ['Mie & Kwetiaw', 'Mie curry', 1, 'kg', 20, 0, 0, 'pcs'],
  ['Prep & Frozen', 'Mix soy', 1, 'kg', 6, 0, 0, 'pack'],
  ['Prep & Frozen', 'Sambel rujak', 1, 'kg', 4.7, 0, 0, 'pack'],
  ['Prep & Frozen', 'Fish ball', 0.5, 'kg', 39, 0, 0, 'pack'],
  ['Prep & Frozen', 'Fish cake', 0.5, 'kg', 39, 0, 0, 'pack'],
  ['Prep & Frozen', 'Udang', 1, 'kg', 27, 0, 0, 'pack'],
  ['Prep & Frozen', 'Filling shrimp toast', 4, 'porsi', 35, 0, 0, 'pack'],
  ['Prep & Frozen', 'Ayam bali', 6, 'porsi', 9, 0, 0, 'pack'],
  ['Prep & Frozen', 'Uber fries', 1, 'pcs', 19, 0, 0, 'pack'],
  ['Prep & Frozen', 'Mini wonton', 1, 'pcs', 20, 0, 0, 'pack'],
  ['Prep & Frozen', 'Chili oil', 1, 'kg', 5, 0, 0, 'pack'],
  ['Prep & Frozen', 'Sauce dipping', 1, 'kg', 12, 0, 0, 'pack'],
  ['Prep & Frozen', 'Chicken oil', 1, 'kg', 3, 0, 0, 'pack'],
  ['Prep & Frozen', 'Ayam salted egg', 10, 'porsi', 4.9, 0, 0, 'pack'],
  ['Prep & Frozen', 'Beef slice', 10, 'porsi', 2.6, 0, 0, 'pack'],
  ['Prep & Frozen', 'Beef basil', 10, 'porsi', 4.3, 0, 0, 'pack'],
  ['Prep & Frozen', 'Ayam cincang', 10, 'porsi', 11.3, 0, 0, 'pack'],
  ['Prep & Frozen', 'Ayam dice', 20, 'porsi', 5.45, 0, 0, 'pack'],
  ['Prep & Frozen', 'Kaldu laksa', 1, 'porsi', 40, 0, 0, 'pack'],
  ['Prep & Frozen', 'Ayam charsiu', 3, 'pcs', 6, 0, 0, 'pack'],
  ['Prep & Frozen', 'Sambel ijo', 1, 'kg', 13, 0, 0, 'pack'],
  ['Prep & Frozen', 'Sambel Balacan', 1, 'kg', 3.5, 0, 0, 'pack'],
  ['Prep & Frozen', 'Curry paste', 1, 'kg', 13, 0, 0, 'pack'],
  ['Prep & Frozen', 'Ayam curry', 6, 'porsi', 14, 0, 0, 'pack'],
  ['Prep & Frozen', 'Soy cold', 10, 'porsi', 23, 0, 0, 'pack'],

  // Additional Prep & Frozen / Mie items from warehouse master
  ['Prep & Frozen', 'Ayam kampung', 10, 'porsi', 36, 0, 0, 'pack'],
  ['Prep & Frozen', 'Penang paste', 1, 'kg', 6, 0, 0, 'pack'],
  ['Prep & Frozen', 'Bumbu putih', 1, 'kg', 9, 0, 0, 'pack'],
  ['Prep & Frozen', 'Singkong', 1, 'porsi', 49, 0, 0, 'pack'],
  ['Prep & Frozen', 'Chicken stock', 2, 'liter', 91, 0, 0, 'pack'],
  ['Prep & Frozen', 'Chicken loncen', 20, 'porsi', 0, 0, 0, 'pack'],
  ['Prep & Frozen', 'Sweet chili sauce', 1, 'kg', 7, 0, 0, 'pack'],
  ['Prep & Frozen', 'Chicken lapchiong', 0.5, 'kg', 2, 0, 0, 'pack'],
  ['Mie & Kwetiaw', 'Mie kriting', 1, 'kg', 20, 0, 0, 'pcs'],

  // Bahan Dry
  ['Bahan Dry', 'Bihun mujair', 1, 'pack', 35, 0, 0, 'pack'],
  ['Bahan Dry', 'Tepung kobe', 1, 'kg', 14, 0, 0, 'pack'],
  ['Bahan Dry', 'Tepung tapioka', 1, 'kg', 3, 0, 0, 'pack'],
  ['Bahan Dry', 'Palm sugar', 1, 'pack', 33, 0, 0, 'pack'],
  ['Bahan Dry', 'Tepung beras', 1, 'pack', 3, 0, 0, 'pack'],
  ['Bahan Dry', 'MSG', 1, 'kg', 6, 0, 0, 'pack'],
  ['Bahan Dry', 'Garam', 1, 'kg', 2, 0, 0, 'pack'],
  ['Bahan Dry', 'Margarin', 1, 'kg', 7, 0, 0, 'pack'],
  ['Bahan Dry', 'Kerupuk udang windu', 1, 'karton', 1, 0, 0, 'karton'],
  ['Bahan Dry', 'Bawang goreng', 0.25, 'kg', 15, 0, 0, 'pack'],
  ['Bahan Dry', 'Terigu', 1, 'kg', 2, 0, 0, 'pack'],
  ['Bahan Dry', 'Mie atom', 20, 'pack', 1, 0, 0, 'dus'],
  ['Bahan Dry', 'Mie amoy', 20, 'pack', 4, 0, 0, 'dus'],
  ['Bahan Dry', 'Totole', 1, 'kg', 8, 0, 0, 'pack'],
  ['Bahan Dry', 'Knorr ayam', 1, 'kg', 9, 0, 0, 'pack'],
  ['Bahan Dry', 'Baking powder', 1, 'pack', 2, 0, 0, 'pack'],
  ['Bahan Dry', 'Kapulaga', 1, 'kg', 1, 0, 0, 'pack'],

  // Liquid
  ['Liquid', 'Oyster sauce', 1, 'can', 6, 0, 0, 'can'],
  ['Liquid', 'Sesame oil', 1, 'btl', 7, 0, 0, 'btl'],
  ['Liquid', 'Soyu', 1, 'btl', 9, 0, 0, 'btl'],
  ['Liquid', 'Pickle lettuce', 1, 'dus', 1, 0, 0, 'dus'],
  ['Liquid', 'Fish sauce', 1, 'btl', 21, 0, 0, 'btl'],
  ['Liquid', 'Sweet chili', 12, 'dus', 1, 0, 0, 'dus'],
  ['Liquid', 'Dark soy', 1, 'derigen', 1, 0, 0, 'derigen'],
  ['Liquid', 'Saos tomat', 1, 'derigen', 3, 0, 0, 'derigen'],
  ['Liquid', 'Saos sambel', 1, 'derigen', 1, 0, 0, 'derigen'],
  ['Liquid', 'Santan kara', 12, 'L', 1.33, 0, 0, 'dus'],
  ['Liquid', 'Cuka dixi', 1, 'btl', 4, 0, 0, 'btl'],
  ['Liquid', 'Kecap manis', 1, 'derigen', 0, 0, 0, 'derigen'],

  // Lain-lain
  ['Lain-lain', 'Tisu kitchen', 1, 'dus', 2, 0, 0, 'dus'],
  ['Lain-lain', 'Mobcap', 1, 'pack', 17, 0, 0, 'pack'],
  ['Lain-lain', 'Handglove', 1, 'pack', 17, 0, 0, 'pack'],
  ['Lain-lain', 'Plastik roll buah', 1, 'pcs', 5, 0, 0, 'pcs'],

  // Item Baru / Tambahan
  ['Item Baru / Tambahan', 'Susu', 1, 'can', 0, 0, 0, 'can'],
  ['Item Baru / Tambahan', 'Plastik tomat 12x25', 1, 'pack', 0, 0, 0, 'pack'],
  ['Item Baru / Tambahan', 'Roti tawar', 1, 'loaf', 0, 0, 0, 'loaf'],
  ['Item Baru / Tambahan', 'Plastik tomat 10x20', 1, 'pack', 0, 0, 0, 'pack'],
  ['Item Baru / Tambahan', 'Bread crumb mix', 1, 'kg', 2.48, 0, 0, 'pack'],
];

export function createInitialMasterItems(): MasterItem[] {
  const baseDate = '2026-12-01T00:00:00.000Z';
  return RAW_SEED.map(
    ([kategori, namaBarang, isiPerSat, satHitung, stokAwal, masuk, keluar, satKemasan], idx) => ({
      id: `item-${idx + 1}`,
      no: idx + 1,
      kategori,
      namaBarang,
      isiPerSat,
      satHitung,
      satKemasan: satKemasan || 'pack',
      stokAwal,
      masuk,
      keluar,
      minStok: 5,
      keterangan: '',
      updatedAt: baseDate,
    })
  );
}
