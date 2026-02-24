import React from "react";

export function Card(props: { title?: string; children: React.ReactNode; className?: string }) {
  return (
    <div className={"bg-white rounded-2xl shadow p-5 " + (props.className ?? "")}>
      {props.title ? <div className="text-lg font-semibold mb-3">{props.title}</div> : null}
      {props.children}
    </div>
  );
}
