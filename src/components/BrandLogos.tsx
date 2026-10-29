import React from 'react';

export const Efl3plLogo: React.FC<{
  className?: string;
  size?: 'sm' | 'md' | 'lg';
  isDark?: boolean;
}> = ({ className = '', size = 'md', isDark = true }) => {
  const heights = {
    sm: 'h-7',
    md: 'h-9',
    lg: 'h-12',
  };

  return (
    <div className={`inline-flex items-center select-none ${heights[size]} ${className}`}>
      <svg
        viewBox="0 0 210 72"
        fill="none"
        xmlns="http://www.w3.org/2000/svg"
        className="h-full w-auto"
      >
        {/* "3PL" Bold Geometric Typography */}
        <text
          x="4"
          y="50"
          fill={isDark ? '#CBD5E1' : '#0F172A'}
          fontFamily="Inter, Arial, sans-serif"
          fontWeight="900"
          fontSize="44"
          letterSpacing="-1.5"
        >
          3PL
        </text>

        {/* Vertical Divider Line */}
        <line
          x1="104"
          y1="8"
          x2="104"
          y2="64"
          stroke={isDark ? '#475569' : '#CBD5E1'}
          strokeWidth="3"
          strokeLinecap="round"
        />

        {/* EFL Orange Box with Signature Chamfered Bottom-Right Corner */}
        <path
          d="M118 6 H198 C200.2 6 202 7.8 202 10 V50 L186 66 H118 C115.8 66 114 64.2 114 62 V10 C114 7.8 115.8 6 118 6 Z"
          fill="url(#eflOrangeGrad)"
        />

        {/* "efl" Lowercase Bold White Typography */}
        <text
          x="122"
          y="56"
          fill="#FFFFFF"
          fontFamily="Inter, Arial, sans-serif"
          fontWeight="900"
          fontSize="44"
          letterSpacing="-1.5"
        >
          efl
        </text>

        {/* Registered Trademark Symbol */}
        <circle cx="191" cy="24" r="4.5" stroke="#FFFFFF" strokeWidth="1.3" fill="none" />
        <text
          x="189"
          y="26.5"
          fill="#FFFFFF"
          fontFamily="Inter, Arial, sans-serif"
          fontWeight="700"
          fontSize="6.5"
        >
          R
        </text>

        <defs>
          <linearGradient id="eflOrangeGrad" x1="114" y1="6" x2="202" y2="66" gradientUnits="userSpaceOnUse">
            <stop offset="0%" stopColor="#FF7A1A" />
            <stop offset="100%" stopColor="#E85D04" />
          </linearGradient>
        </defs>
      </svg>
    </div>
  );
};

export const HashLogo: React.FC<{
  className?: string;
  showText?: boolean;
  size?: 'sm' | 'md' | 'lg';
  isDark?: boolean;
}> = ({ className = '', showText = true, size = 'md', isDark = true }) => {
  const iconSizes = {
    sm: 'h-7 w-7',
    md: 'h-9 w-9',
    lg: 'h-14 w-14',
  };

  return (
    <div className={`inline-flex items-center gap-2.5 select-none ${className}`}>
      {/* Stylized Geometric "H" Mark */}
      <svg
        viewBox="0 0 100 100"
        fill="none"
        xmlns="http://www.w3.org/2000/svg"
        className={`${iconSizes[size]} shrink-0`}
      >
        <defs>
          <linearGradient id="hashLeftGrad" x1="15" y1="10" x2="55" y2="90" gradientUnits="userSpaceOnUse">
            <stop offset="0%" stopColor="#0F172A" />
            <stop offset="55%" stopColor="#023E8A" />
            <stop offset="100%" stopColor="#0077B6" />
          </linearGradient>
          <linearGradient id="hashRightGrad" x1="50" y1="10" x2="85" y2="90" gradientUnits="userSpaceOnUse">
            <stop offset="0%" stopColor="#9D4EDD" />
            <stop offset="50%" stopColor="#5A189A" />
            <stop offset="100%" stopColor="#0077B6" />
          </linearGradient>
        </defs>

        {/* Left Pillar of Stylized H */}
        <path
          d="M34 12 C23 12 16 19 16 30 V54 C20 47 27 44 36 44 H52 L57 30 H36 V12 H34 Z"
          fill="url(#hashLeftGrad)"
        />
        <path
          d="M16 64 V88 H24 C34 88 40 81 42 71 L47 54 H32 C23 54 18 58 16 64 Z"
          fill="url(#hashLeftGrad)"
        />

        {/* Right Pillar of Stylized H */}
        <path
          d="M84 12 C74 12 67 19 64 29 L59 46 H74 C80 46 83 43 84 38 V12 Z"
          fill="url(#hashRightGrad)"
        />
        <path
          d="M55 56 L50 70 H64 V88 H70 C78 88 84 82 84 73 V47 C80 53 73 56 64 56 H55 Z"
          fill="url(#hashRightGrad)"
        />
      </svg>

      {showText && (
        <div className="flex flex-col">
          <div
            className={`flex items-center tracking-[0.22em] font-black text-sm leading-none ${
              isDark ? 'text-white' : 'text-slate-900'
            }`}
          >
            <span>HASH</span>
          </div>
          <div className="flex items-center gap-1.5 mt-1">
            <span className="h-[2px] w-3 bg-blue-500 rounded-full" />
            <span
              className={`text-[8.5px] font-bold tracking-[0.18em] uppercase ${
                isDark ? 'text-indigo-300' : 'text-indigo-600'
              }`}
            >
              Software Solutions
            </span>
            <span className="h-[2px] w-3 bg-purple-500 rounded-full" />
          </div>
        </div>
      )}
    </div>
  );
};
