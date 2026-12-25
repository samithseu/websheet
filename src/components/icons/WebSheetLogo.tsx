import type React from "react";

export interface WebSheetLogoProps extends React.SVGProps<SVGSVGElement> {
  size?: number | string;
  className?: string;
}

export const WebSheetLogo: React.FC<WebSheetLogoProps> = ({
  size = 24,
  className = "",
  ...props
}) => (
  <svg
    viewBox="0 0 24 24"
    width={size}
    height={size}
    fill="none"
    xmlns="http://www.w3.org/2000/svg"
    className={className}
    aria-hidden="true"
    {...props}
  >
    <rect
      width="20"
      height="20"
      x="2"
      y="2"
      rx="4"
      fill="var(--accent)"
      className="transition-colors"
    />
    <rect width="7" height="4" x="5" y="6" rx="1" fill="#ffffff" />
    <rect width="7" height="4" x="13" y="6" rx="1" fill="#ffffff" fillOpacity="0.8" />
    <rect width="7" height="4" x="5" y="11" rx="1" fill="#ffffff" fillOpacity="0.8" />
    <rect width="7" height="4" x="13" y="11" rx="1" fill="#ffffff" />
    <rect width="7" height="4" x="5" y="16" rx="1" fill="#ffffff" />
    <rect width="7" height="4" x="13" y="16" rx="1" fill="#ffffff" fillOpacity="0.8" />
  </svg>
);
