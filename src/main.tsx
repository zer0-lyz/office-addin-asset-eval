import React from "react";
import ReactDOM from "react-dom/client";
import { useEffect, useState } from "react";
import AssistantPage from "./components/AssistantPage";
import TableSettingsPage from "./App";
import "./styles.css";

function resolveTaskpanePage() {
  if (typeof window === "undefined") {
    return "assistant";
  }

  const hash = window.location.hash.replace(/^#/, "");
  const params = new URLSearchParams(hash);
  const page = params.get("page");

  return page === "table-settings" ? "table-settings" : "assistant";
}

function Root() {
  const [page, setPage] = useState(resolveTaskpanePage);

  useEffect(() => {
    const handleHashChange = () => {
      setPage(resolveTaskpanePage());
    };

    window.addEventListener("hashchange", handleHashChange);
    return () => window.removeEventListener("hashchange", handleHashChange);
  }, []);

  return page === "table-settings" ? <TableSettingsPage /> : <AssistantPage />;
}

ReactDOM.createRoot(document.getElementById("root") as HTMLElement).render(
  <React.StrictMode>
    <Root />
  </React.StrictMode>
);
