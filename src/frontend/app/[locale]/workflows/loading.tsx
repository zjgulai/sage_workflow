export default function Loading() {
  return (
    <div style={{ padding: "40px 0" }}>
      <div className="skeleton" style={{ width: "40%", height: 28, marginBottom: 8 }} />
      <div className="skeleton" style={{ width: "60%", height: 16, marginBottom: 28 }} />
      <div className="skill-grid">
        {Array.from({ length: 6 }).map((_, i) => (
          <div key={i} className="skill-card">
            <div className="skeleton" style={{ width: 36, height: 36, marginBottom: 8 }} />
            <div className="skeleton" style={{ width: "70%", height: 18, marginBottom: 6 }} />
            <div className="skeleton" style={{ width: "100%", height: 28 }} />
          </div>
        ))}
      </div>
    </div>
  );
}
