"use client";

import { useState } from "react";
import type { PackPage } from "@/lib/types";

function src(slug: string, img: string): string {
  return `/previews/${slug}/${img.split("/").pop() ?? img}`;
}

/** Web v5 captures: tab per device, tall images shown in a scrollable frame. */
export default function WebGallery({
  slug,
  pages,
  displayName,
}: {
  slug: string;
  pages: PackPage[];
  displayName: string;
}) {
  const [active, setActive] = useState(0);
  const cur = pages[active];
  const parts = cur.imgs?.length ? cur.imgs : [cur.img];
  const narrow = cur.id === "mobile";

  return (
    <div className="web-gallery">
      <div className="web-tabs" role="tablist">
        {pages.map((p, i) => (
          <button
            key={p.id}
            type="button"
            role="tab"
            aria-selected={i === active}
            className={`web-tab${i === active ? " web-tab-on" : ""}`}
            onClick={() => setActive(i)}
          >
            {p.label}
          </button>
        ))}
      </div>
      <div className={`web-frame${narrow ? " web-frame-narrow" : ""}`} tabIndex={0}>
        {parts.map((img, i) => (
          // eslint-disable-next-line @next/next/no-img-element
          <img
            key={img}
            src={src(slug, img)}
            alt={`${displayName} — ${cur.label} ${parts.length > 1 ? `(${i + 1}/${parts.length})` : ""}`}
            loading={i === 0 ? "eager" : "lazy"}
          />
        ))}
      </div>
      <p className="web-frame-hint">프레임 안에서 스크롤하면 전체 페이지를 볼 수 있습니다.</p>
    </div>
  );
}
