import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { BannerApp } from "./components/BannerApp";
import { SettingsApp } from "./components/SettingsApp";
import "./styles/app.css";

const root = document.getElementById("root");

if (!root) {
  throw new Error("Missing root element");
}

createRoot(root).render(
  <StrictMode>
    {window.location.hash.includes("banner") ? <BannerApp /> : <SettingsApp />}
  </StrictMode>,
);
