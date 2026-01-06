import React from "react";
import Grid from "./Grid";
import "./App.css";

function App() {
  return (
    <div className="App">
      <h1>AG Grid Excel-like Selection</h1>
      <p>Use Shift + Up/Down to select multiple rows.</p>
      <Grid />
    </div>
  );
}

export default App;
