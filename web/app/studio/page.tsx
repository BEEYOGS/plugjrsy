import type { Metadata } from "next";
import JerseyStudioApp from "@/components/JerseyStudioApp";

export const metadata: Metadata = {
  title: "Studio Web",
  description:
    "Validasi CSV order, simulasi grading multi-panel, dan preview nesting roll Skyline Bottom-Left langsung di browser.",
};

export default function StudioPage() {
  return (
    <main className="flex-1">
      <JerseyStudioApp />
    </main>
  );
}
