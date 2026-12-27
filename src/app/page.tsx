import { getSession } from "@/lib/tekron/auth";
import { MainControllerClient } from "@/components/MainControllerClient";

export const dynamic = "force-dynamic";

export default async function HomePage() {
  const session = await getSession("main");
  return <MainControllerClient initialAuthenticated={Boolean(session)} />;
}
