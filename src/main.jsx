import React from "react";
import { createRoot } from "react-dom/client";
import GlassesFactoryMVP from "./App.jsx";

createRoot(document.getElementById("root")).render(
  <React.StrictMode>
    <GlassesFactoryMVP />
  </React.StrictMode>
);
