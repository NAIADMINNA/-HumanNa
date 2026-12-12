import { Component, type ErrorInfo, type ReactNode } from 'react';
import { AlertTriangle, RefreshCw } from 'lucide-react';

interface ErrorBoundaryProps {
  children: ReactNode;
}

interface ErrorBoundaryState {
  hasError: boolean;
  message: string;
}

export class ErrorBoundary extends Component<
  ErrorBoundaryProps,
  ErrorBoundaryState
> {
  constructor(props: ErrorBoundaryProps) {
    super(props);
    this.state = { hasError: false, message: '' };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      message: error.message || 'เกิดข้อผิดพลาดที่ไม่คาดคิด',
    };
  }

  componentDidCatch(error: Error, info: ErrorInfo): void {
    console.error('Application ErrorBoundary caught:', error, info);
  }

  render() {
    if (this.state.hasError) {
      return (
        <div className="min-h-screen flex items-center justify-center p-6 bg-gradient-to-br from-[#EAF6FF] via-[#F4FAFF] to-[#E6FBF0]">
          <div className="clay-card max-w-md w-full p-6 text-center space-y-4">
            <div className="w-12 h-12 rounded-2xl bg-amber-100 text-amber-700 flex items-center justify-center mx-auto">
              <AlertTriangle className="w-6 h-6" />
            </div>
            <div className="space-y-1">
              <h1 className="font-display text-base font-bold text-[#143254]">
                เกิดข้อผิดพลาดในการแสดงผลระบบ
              </h1>
              <p className="text-xs text-[#486B94] leading-relaxed">
                กรุณารีเฟรชหน้าเว็บเพื่อเชื่อมต่อข้อมูลใหม่ หากยังพบปัญหาให้ตรวจสอบการเชื่อมต่ออินเทอร์เน็ต
              </p>
            </div>
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="clay-btn-primary inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold cursor-pointer"
            >
              <RefreshCw className="w-3.5 h-3.5" />
              <span>รีเฟรชหน้าเว็บ</span>
            </button>
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}
