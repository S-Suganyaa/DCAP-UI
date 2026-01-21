import axios from "axios";
import { API_ENDPOINT } from "./apiConfig";

const httpClient = axios.create({
  baseURL: API_ENDPOINT,
  withCredentials: true, // REQUIRED for AD cookies
  headers: {
    "Content-Type": "application/json",
  },
});

export default httpClient;