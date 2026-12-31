export function Unavailable({ title }: { title: string }) {
  return (
    <>
      <h1>{title}</h1>
      <div className="card">
        <p>This module is not yet available in Phase 1. Results are not estimated or filled with placeholder figures.</p>
      </div>
    </>
  );
}
