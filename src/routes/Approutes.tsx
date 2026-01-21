import { BrowserRouter, Routes, Route, Navigate } from "react-router-dom";
import List from "../pages/Project/List";
import ProtectedRoute from "./ProtectedRoute";
import Login from "../pages/Login/Login";
import Success from "../Success";

const AppRoutes = () => (
  <BrowserRouter>
    <Routes>
      {/* Public login page at root */}
      <Route path="/" element={<Login />} />
      <Route path="/success" element={<Success />} />
      
      {/* Protected app pages under /app */}
      <Route
        path="/app"
        element={
          <ProtectedRoute>
            <List />
          </ProtectedRoute>
        }
      />

      {/* Fallback: send unknown paths to login */}
      <Route path="*" element={<Navigate to="/" replace />} />
    </Routes>
  </BrowserRouter>
);

export default AppRoutes;
