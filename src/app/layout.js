import './globals.css';
import FirstVisitIntro from '../components/FirstVisitIntro';

export const metadata = {
  title: 'Məktəb Qiymətləndirmə Portalı',
  description: 'UTİS əsaslı elektron summativ qiymətləndirmə sistemi',
};

export default function RootLayout({ children }) {
  return (
    <html lang="az">
      <head>
        <script src="https://cdn.tailwindcss.com/3.4.17"></script>
      </head>
      <body className="min-h-screen antialiased bg-slate-50 text-slate-800">
        <FirstVisitIntro />
        {children}
      </body>
    </html>
  );
}
