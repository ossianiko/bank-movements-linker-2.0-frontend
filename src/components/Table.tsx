import React from "react";

export function Table(props: { headers: string[]; children: React.ReactNode }) {
  return (
    <div className="overflow-auto border border-slate-200 rounded-2xl">
      <table className="min-w-full text-sm">
        <thead className="bg-slate-100">
          <tr>
            {props.headers.map((h) => (
              <th key={h} className="text-left px-3 py-2 font-semibold text-slate-700">
                {h}
              </th>
            ))}
          </tr>
        </thead>
        <tbody className="divide-y divide-slate-200">{props.children}</tbody>
      </table>
    </div>
  );
}
