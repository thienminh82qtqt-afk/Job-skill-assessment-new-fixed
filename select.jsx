import React from 'react'
export function Select({ value, onValueChange, children, className='' }) {
  return <select className={`select ${className}`} value={value} onChange={(e)=>onValueChange?.(e.target.value)}>{children}</select>
}
export function SelectItem({ value, children }) { return <option value={value}>{children}</option> }
