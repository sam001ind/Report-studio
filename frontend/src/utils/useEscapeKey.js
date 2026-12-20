import { useEffect } from 'react';

const useEscapeKey = (isActive, onEscape) => {
  useEffect(() => {
    if (!isActive || typeof onEscape !== 'function') return undefined;
    const handleKeyDown = (event) => {
      if (event.key === 'Escape') {
        event.stopPropagation();
        onEscape(event);
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isActive, onEscape]);
};

export default useEscapeKey;
