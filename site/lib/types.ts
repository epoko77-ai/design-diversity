// Client-safe types and constants. No Node.js imports — safe for client components.

export type Axes = {
  color?: string;
  type?: string;
  layout?: string;
  space?: string;
  motion?: string;
};

export type PackPage = {
  id: string;
  label: string;
  img: string;
  /** web v5: tall captures split into several WebP parts (top to bottom) */
  imgs?: string[];
};

export type CatalogPack = {
  slug: string;
  track: "ppt" | "web" | "deck";
  family: string;
  display_name: string;
  summary: string;
  axes: Axes;
  preview: string;
  status: string;
  category?: string;
  pages?: PackPage[];
  /** v5 packs ship an editable native .pptx template */
  spec_version?: string;
  template?: string;
  slide_count?: number;
};

export const isV5 = (p: { spec_version?: string; template?: string }): boolean =>
  p.spec_version === "v5" && !!p.template;

/** Site-served preview path; follows the catalog's preview extension (png or webp). */
export function previewSrc(p: { slug: string; preview?: string }): string {
  const ext = p.preview?.endsWith(".webp") ? "webp" : "png";
  return `/previews/${p.slug}.${ext}`;
}

export type Catalog = {
  version: number;
  updated: string;
  schema: string;
  packs: CatalogPack[];
};

export const AXIS_LABELS: Record<keyof Axes, string> = {
  color: "색채",
  type: "타이포",
  layout: "레이아웃",
  space: "여백",
  motion: "모션",
};

export const TRACK_LABELS: Record<string, string> = {
  ppt: "PPT",
  web: "웹",
  deck: "HTML 발표",
};
