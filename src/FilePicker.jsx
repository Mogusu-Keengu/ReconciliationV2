// export default function FilePicker({ title, hint, accept, onChange }) {
//   return (
//     <label className="block cursor-pointer rounded-lg border border-dashed border-[#2f3d4b] bg-[#1a232c] px-[18px] py-[24px]">
//       <input
//         type="file"
//         multiple
//         accept={accept}
//         onChange={(e) => onChange(Array.from(e.target.files))}
//         className="block text-[13px] text-white"
//       />
//       <div className="mt-1 text-[15px] font-semibold text-white">{title}</div>
//       <div className="mt-1 text-[13px] text-[#8da2b8]">{hint}</div>
//     </label>
//   );
// }


export default function FilePicker({ title, hint, accept, items, onAdd, onClear }) {
  const add = (list) => list.length && onAdd(Array.from(list));
  return (
    <div
      onDragOver={(e) => e.preventDefault()}
      onDrop={(e) => { e.preventDefault(); add(e.dataTransfer.files); }}
      className={`rounded-lg border-2 p-4 text-center ${items.length ? "border-emerald-500" : "border-dashed border-[#2f3d4b]"}`}
    >
      <label className="block cursor-pointer">
        <input
          type="file" multiple accept={accept} className="hidden"
          onChange={(e) => { add(e.target.files); e.target.value = ""; }}
        />
        <div className="text-[15px] font-semibold">{title}</div>
        <div className="mt-1 text-[13px] text-[#8da2b8]">{hint}</div>
        <div className="mt-2 text-[13px] text-emerald-400">
          {items.length ? `✓ ${items.length} loaded. Drop or click to add more` : "Drop files or click to choose"}
        </div>
      </label>
      {items.map((item) => <div key={item} className="text-xs">{item}</div>)}
      {items.length > 0 && (
        <button onClick={onClear} className="mt-2 text-xs text-[#8da2b8] underline">Clear</button>
      )}
    </div>
  );
}