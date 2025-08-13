import React from 'react'
export function Card({ className='', children }) { return <div className={`card ${className}`}>{children}</div> }
export function CardHeader({ children }) { return <div className="card-header">{children}</div> }
export function CardTitle({ children }) { return <div className="card-title">{children}</div> }
export function CardContent({ children, className='' }) { return <div className={`card-content ${className}`}>{children}</div> }
