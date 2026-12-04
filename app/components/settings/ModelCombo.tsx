import { ChevronDown } from "lucide-react";
import { useRef, useState } from "react";
import { Input } from "@/components/ui/input";
import { cn } from "@/lib/utils";

/**
 * A model name the user can type, with the known models to pick from. Not a <datalist>: that only lists the
 * options containing what is already typed, so with a model filled in the rest can't be picked. Here opening
 * the list shows every model; typing narrows it.
 */
export function ModelCombo({
  id,
  value,
  options,
  placeholder,
  onChange,
}: {
  id: string;
  value: string;
  options: string[];
  placeholder?: string;
  onChange: (value: string) => void;
}) {
  const [open, setOpen] = useState(false);
  /** Narrow to what is typed only after the user types, not to the value the field opened with. */
  const [filtering, setFiltering] = useState(false);
  const [active, setActive] = useState(-1);
  const listRef = useRef<HTMLUListElement>(null);
  const q = value.trim().toLowerCase();
  const shown = filtering && q ? options.filter((o) => o.toLowerCase().includes(q)) : options;

  function show(on: boolean) {
    setOpen(on);
    setFiltering(false);
    setActive(on ? options.indexOf(value) : -1);
  }

  function pick(o: string) {
    onChange(o);
    setOpen(false);
  }

  function move(delta: number) {
    if (!open) return show(true);
    if (!shown.length) return;
    const next = (active + delta + shown.length) % shown.length;
    setActive(next);
    listRef.current?.children[next]?.scrollIntoView({ block: "nearest" });
  }

  return (
    <div className="relative min-w-0 flex-1">
      <Input
        id={id}
        className="h-8 pr-8 font-mono text-xs"
        role="combobox"
        aria-expanded={open}
        aria-controls={`${id}-list`}
        autoComplete="off"
        spellCheck={false}
        value={value}
        placeholder={placeholder}
        onChange={(e) => {
          onChange(e.target.value);
          setOpen(true);
          setFiltering(true);
          setActive(-1);
        }}
        onClick={() => !open && show(true)}
        onBlur={() => setOpen(false)}
        onKeyDown={(e) => {
          if (e.nativeEvent.isComposing) return;
          if (e.key === "ArrowDown" || e.key === "ArrowUp") {
            e.preventDefault();
            move(e.key === "ArrowDown" ? 1 : -1);
          } else if (e.key === "Enter" && open && shown[active]) {
            e.preventDefault();
            pick(shown[active]);
          } else if (e.key === "Escape" && open) {
            e.preventDefault();
            e.stopPropagation();
            setOpen(false);
          }
        }}
      />
      <button
        type="button"
        tabIndex={-1}
        aria-label="显示全部模型"
        className="absolute top-1/2 right-1.5 flex size-6 -translate-y-1/2 items-center justify-center rounded text-muted-foreground hover:text-foreground"
        // Keep the focus in the field (its blur would close the list this opens).
        onMouseDown={(e) => {
          e.preventDefault();
          document.getElementById(id)?.focus();
          show(!open);
        }}
      >
        <ChevronDown className="size-4" />
      </button>
      {open && shown.length > 0 && (
        <ul
          ref={listRef}
          id={`${id}-list`}
          role="listbox"
          className="absolute top-full right-0 left-0 z-50 mt-1 max-h-60 overflow-y-auto rounded-md border bg-popover py-1 shadow-md"
        >
          {shown.map((o, i) => (
            <li
              key={o}
              role="option"
              aria-selected={o === value}
              className={cn(
                "cursor-default truncate px-2.5 py-1.5 font-mono text-xs",
                i === active ? "bg-accent text-accent-foreground" : "hover:bg-accent/60",
                o === value && "font-semibold",
              )}
              onMouseDown={(e) => {
                e.preventDefault();
                pick(o);
              }}
              onMouseEnter={() => setActive(i)}
            >
              {o}
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}
