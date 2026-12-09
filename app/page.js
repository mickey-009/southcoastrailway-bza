import CertificateStudio from '../components/CertificateStudio';

export default function Home() {
  return (
    <main className="page">
      <header className="page-header">
        <h1>SOUTH COAST RAILWAY / BZA / CERTIFICATE GENERATOR HUB </h1>
        <p>
          1. Upload your Excel sheet &nbsp;→&nbsp; 2. Upload the template &nbsp;→&nbsp;
          3. Place the fields &nbsp;→&nbsp; 4. Download everything as a ZIP
        </p>
      </header>
      <CertificateStudio />
    </main>
  );
}
