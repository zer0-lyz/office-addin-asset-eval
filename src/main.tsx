import React from "react";
import ReactDOM from "react-dom/client";
import { useEffect, useState } from "react";
import AssistantPage from "./components/AssistantPage";
import TableSettingsPage from "./App";
import "./styles.css";

type TaskpanePage = "assistant" | "table-settings";

function normalizeTaskpanePage(value: string | null | undefined): TaskpanePage {
  return value === "table-settings" ? "table-settings" : "assistant";
}

function resolveTaskpanePage() {
  if (typeof window === "undefined") {
    return "assistant";
  }

  const params = new URLSearchParams(window.location.search);
  const page = params.get("page");

  return normalizeTaskpanePage(page);
}

function Root() {
  const [page, setPage] = useState(resolveTaskpanePage);

  useEffect(() => {
    const handleNavigation = () => {
      setPage(resolveTaskpanePage());
    };

    window.addEventListener("popstate", handleNavigation);
    window.addEventListener("hashchange", handleNavigation);

    return () => {
      window.removeEventListener("popstate", handleNavigation);
      window.removeEventListener("hashchange", handleNavigation);
    };
  }, []);

  return page === "table-settings" ? <TableSettingsPage /> : <AssistantPage />;
}

ReactDOM.createRoot(document.getElementById("root") as HTMLElement).render(
  <React.StrictMode>
    <Root />
  </React.StrictMode>
);
