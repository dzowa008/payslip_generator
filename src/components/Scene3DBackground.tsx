interface Scene3DBackgroundProps {
  className?: string
}

export function Scene3DBackground({ className = '' }: Scene3DBackgroundProps) {
  return (
    <div className={`pointer-events-none absolute inset-0 overflow-hidden ${className}`} aria-hidden="true">
      <div
        className="absolute -top-24 -left-24 h-96 w-96 rounded-3xl bg-gradient-to-br from-brand-400/30 to-brand-700/10 blur-2xl animate-float-slow"
        style={{ transform: 'rotate(12deg)' }}
      />
      <div
        className="absolute top-1/3 -right-20 h-80 w-80 rounded-full bg-gradient-to-br from-sky-300/30 to-brand-500/10 blur-2xl animate-float-slow"
        style={{ animationDelay: '-2.5s' }}
      />
      <div
        className="absolute bottom-0 left-1/4 h-72 w-72 rounded-3xl bg-gradient-to-tr from-brand-300/20 to-cyan-200/10 blur-2xl animate-float-slow"
        style={{ animationDelay: '-5s', transform: 'rotate(-8deg)' }}
      />
      <div className="absolute inset-0 opacity-[0.35]">
        <div
          className="h-full w-full"
          style={{
            backgroundImage:
              'linear-gradient(rgba(29,115,235,0.07) 1px, transparent 1px), linear-gradient(90deg, rgba(29,115,235,0.07) 1px, transparent 1px)',
            backgroundSize: '48px 48px',
            transform: 'perspective(600px) rotateX(28deg) scale(1.4)',
            transformOrigin: 'center top',
          }}
        />
      </div>
    </div>
  )
}
