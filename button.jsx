import React from 'react'
export function Button({ children, className = '', variant='primary', ...props }) {
  const variants = { primary: 'btn btn-primary', secondary: 'btn', ghost: 'btn border-0 shadow-none' }
  return <button className={`${variants[variant] || variants.primary} ${className}`} {...props}>{children}</button>
}
