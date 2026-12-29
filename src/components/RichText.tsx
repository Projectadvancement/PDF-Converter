import React from 'react';

/** Shows **words between double stars** in bold. */
export const RichText: React.FC<{ text: string }> = ({ text }) => (
  <>{text.split('**').map((part, i) => (i % 2 === 1 ? <strong key={i}>{part}</strong> : part))}</>
);
