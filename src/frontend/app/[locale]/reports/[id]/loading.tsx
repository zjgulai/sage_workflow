export default function Loading() {
  return (
    <div style={{ padding: "20px 0" }}>
      <div className="skeleton" style={{ width: 120, height: 16, marginBottom: 20 }} />
      <div className="skeleton" style={{ width: "60%", height: 32, marginBottom: 12 }} />
      <div className="skeleton" style={{ width: "80%", height: 20, marginBottom: 28 }} />
      <div className="detail-grid">
        {[1, 2, 3, 4].map((i) => (
          <div key={i} className="skeleton" style={{ height: 120 }} />
        ))}
      </div>
    </div>
  );
}
