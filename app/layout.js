import './globals.css';

export const metadata = {
  title: 'Certificate Generator',
  description: 'Generate certificates from an Excel sheet and a template.',
};

export default function RootLayout({ children }) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}
