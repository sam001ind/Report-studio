import { Component } from 'react';
import { AlertTriangle, RotateCw, Home } from 'lucide-react';

class ErrorBoundary extends Component {
  constructor(props) {
    super(props);
    this.state = { hasError: false, error: null, errorInfo: null };
  }

  static getDerivedStateFromError() {
    return { hasError: true };
  }

  componentDidCatch(error, errorInfo) {
    console.error("Error Boundary Caught:", error, errorInfo);
    this.setState({ error, errorInfo });
  }

  handleReturnPortal = () => {
    this.setState({ hasError: false, error: null, errorInfo: null });
    window.location.hash = '#/';
  };

  render() {
    if (this.state.hasError) {
      return (
        <div
          className="og-auth-mesh"
          style={{
            minHeight: '100vh',
            width: '100%',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            padding: '24px',
            background: 'var(--bg)',
            color: 'var(--ink)'
          }}
        >
          <div
            className="card"
            style={{
              maxWidth: '560px',
              width: '100%',
              padding: '32px 28px',
              borderRadius: '18px',
              boxShadow: 'var(--shadow)',
              textAlign: 'center',
              margin: 0
            }}
          >
            <div
              style={{
                width: '52px',
                height: '52px',
                borderRadius: '14px',
                background: 'var(--danger-soft)',
                color: 'var(--danger-ink)',
                border: '1px solid var(--danger)',
                display: 'inline-flex',
                alignItems: 'center',
                justifyContent: 'center',
                marginBottom: '14px'
              }}
            >
              <AlertTriangle size={24} />
            </div>

            <h2 style={{ margin: '0 0 8px 0', color: 'var(--ink)' }}>Something went wrong</h2>
            <p style={{ margin: '0 0 20px 0', color: 'var(--muted)', fontSize: '13.5px', lineHeight: 1.55 }}>
              This module hit an unexpected rendering error. Your saved local data has not been lost.
            </p>

            <div style={{ display: 'flex', justifyContent: 'center', gap: '10px', flexWrap: 'wrap', marginBottom: '18px' }}>
              <button
                type="button"
                onClick={() => window.location.reload()}
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '9px 18px' }}
              >
                <RotateCw size={14} /> Reload Module
              </button>
              <button
                type="button"
                className="secondary"
                onClick={this.handleReturnPortal}
                style={{ display: 'inline-flex', alignItems: 'center', gap: '6px', padding: '9px 18px' }}
              >
                <Home size={14} /> Return to Portal
              </button>
            </div>

            <details
              style={{
                textAlign: 'left',
                background: 'var(--surface-subtle)',
                border: '1px solid var(--line)',
                borderRadius: '10px',
                padding: '10px 14px',
                fontSize: '12px',
                color: 'var(--muted)'
              }}
            >
              <summary style={{ cursor: 'pointer', fontWeight: 600, color: 'var(--ink)' }}>
                Technical Error Details
              </summary>
              <pre
                style={{
                  whiteSpace: 'pre-wrap',
                  wordBreak: 'break-word',
                  margin: '10px 0 0 0',
                  fontSize: '11.5px',
                  maxHeight: '220px',
                  overflowY: 'auto',
                  color: 'var(--danger-ink)'
                }}
              >
                {this.state.error && this.state.error.toString()}
                {'\n'}
                {this.state.errorInfo && this.state.errorInfo.componentStack}
              </pre>
            </details>
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}

export default ErrorBoundary;
