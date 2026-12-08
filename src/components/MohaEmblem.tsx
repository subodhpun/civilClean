import React from 'react';

interface MohaEmblemProps {
  size?: number;
  className?: string;
}

/**
 * Official National Emblem of Nepal used by the Ministry of Home Affairs (गृह मन्त्रालय).
 * Stored locally under /public/assets/aistudio/image_db0eb145.png for 100% offline rendering.
 */
export const MohaEmblem: React.FC<MohaEmblemProps> = ({ size = 44, className = '' }) => {
  return (
    <span
      style={{ width: size, height: size }}
      className={`inline-flex items-center justify-center rounded-full bg-white p-1 ring-2 ring-[#D4A64A]/85 shadow-sm shrink-0 overflow-hidden ${className}`}
    >
      <img
        src="/assets/aistudio/image_db0eb145.png"
        alt="Government of Nepal National Emblem — Ministry of Home Affairs"
        className="w-full h-full object-contain select-none"
        draggable={false}
      />
    </span>
  );
};
