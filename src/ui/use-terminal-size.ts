import { useEffect, useState } from "react";
import { useStdout } from "ink";

export type TerminalSize = { width: number; height: number };

export function useTerminalSize(): TerminalSize {
  const { stdout } = useStdout();
  const read = (): TerminalSize => ({ width: stdout?.columns ?? 80, height: stdout?.rows ?? 24 });
  const [size, setSize] = useState(read);
  useEffect(() => {
    if (!stdout) return;
    const resize = () => setSize(read());
    stdout.on("resize", resize);
    return () => { stdout.off("resize", resize); };
  }, [stdout]);
  return size;
}
