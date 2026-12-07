export type JenisTransaksi = "masuk" | "keluar";

export interface ItemTransaksi {
  id: string;
  nama: string;
  qty: number;
  tipe?: JenisTransaksi;
}

export interface ItemStokRekap {
  nama: string;
  masuk: number;
  keluar: number;
  stok: number;
}

export function hitungUlangStok(
  barangMasuk: ItemTransaksi[],
  barangKeluar: ItemTransaksi[],
  stokAwal: Record<string, number> = {}
): ItemStokRekap[] {
  const map = new Map<string, ItemStokRekap>();

  const ambilAtauBuat = (namaMentah: unknown): ItemStokRekap | null => {
    const nama = String(namaMentah ?? "").trim();
    if (!nama) return null;
    const kunci = nama.toLowerCase();
    if (!map.has(kunci)) {
      const awal = Number(stokAwal[nama] ?? stokAwal[kunci] ?? 0);
      map.set(kunci, {
        nama,
        masuk: 0,
        keluar: 0,
        stok: Number.isFinite(awal) ? awal : 0,
      });
    }
    return map.get(kunci)!;
  };

  for (const [nama, qtyAwal] of Object.entries(stokAwal)) {
    const item = ambilAtauBuat(nama);
    if (item) {
      const n = Number(qtyAwal);
      item.stok = Number.isFinite(n) ? n : 0;
    }
  }

  for (const row of barangMasuk ?? []) {
    const item = ambilAtauBuat(row?.nama);
    const qty = Number(row?.qty);
    if (item && Number.isFinite(qty) && qty > 0) item.masuk += qty;
  }

  for (const row of barangKeluar ?? []) {
    const item = ambilAtauBuat(row?.nama);
    const qty = Number(row?.qty);
    if (item && Number.isFinite(qty) && qty > 0) item.keluar += qty;
  }

  return Array.from(map.values()).map((d) => ({
    ...d,
    stok: d.stok + d.masuk - d.keluar,
  }));
}

export function editDanHitungStok(params: {
  tipe: JenisTransaksi;
  id: string;
  namaBaru: string;
  qtyBaru: number | string;
  barangMasuk: ItemTransaksi[];
  barangKeluar: ItemTransaksi[];
  stokAwal?: Record<string, number>;
}) {
  const nama = String(params.namaBaru ?? "").trim();
  const qty = Number(params.qtyBaru);

  if (!nama) return { ok: false as const, pesan: "Nama item wajib diisi." };
  if (!Number.isFinite(qty) || qty <= 0) {
    return { ok: false as const, pesan: "Qty harus angka lebih dari 0." };
  }

  const updateList = (list: ItemTransaksi[]) =>
    list.map((it) => (it.id === params.id ? { ...it, nama, qty } : it));

  const barangMasuk =
    params.tipe === "masuk" ? updateList(params.barangMasuk) : params.barangMasuk;
  const barangKeluar =
    params.tipe === "keluar" ? updateList(params.barangKeluar) : params.barangKeluar;

  const rekapStok = hitungUlangStok(barangMasuk, barangKeluar, params.stokAwal);
  return { ok: true as const, barangMasuk, barangKeluar, rekapStok };
}

export function hapusDanHitungStok(params: {
  tipe: JenisTransaksi;
  id: string;
  barangMasuk: ItemTransaksi[];
  barangKeluar: ItemTransaksi[];
  stokAwal?: Record<string, number>;
}) {
  const barangMasuk =
    params.tipe === "masuk"
      ? params.barangMasuk.filter((it) => it.id !== params.id)
      : params.barangMasuk;
  const barangKeluar =
    params.tipe === "keluar"
      ? params.barangKeluar.filter((it) => it.id !== params.id)
      : params.barangKeluar;

  const rekapStok = hitungUlangStok(barangMasuk, barangKeluar, params.stokAwal);
  return { barangMasuk, barangKeluar, rekapStok };
}
