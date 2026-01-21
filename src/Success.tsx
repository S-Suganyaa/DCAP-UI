import React, { useEffect, useState } from "react";
import { useMsal, useAccount } from "@azure/msal-react";
import type { AccountInfo } from "@azure/msal-browser";
import { useNavigate } from "react-router-dom";
import axios from "axios";

const Success: React.FC = () => {
  const { instance } = useMsal();
  const accounts = instance.getAllAccounts();
  const account: AccountInfo | undefined = useAccount(accounts[0]) ?? undefined;
  const navigate = useNavigate();
  const [isLoading, setIsLoading] = useState<boolean>(true);

  useEffect(() => {
  
    if (!account) {
      setIsLoading(false);
      return;
    }

    try {
      const environment: string = import.meta.env.VITE_APP_ENV || 
                                   import.meta.env.REACT_APP_ENV || 
                                   "local";
      
      if (environment === "local") {
        import(`../config.${environment}.json`).then((res: any) => {
          //const authConfig = localStorage.getItem("authConfig");
          let tokenRequest: any = {
            account: account,
            scopes: ["https://ABSAuthUAT.onmicrosoft.com/MyAPI/access"]
          };
          acquireToken(tokenRequest);
        });
      } else {
        const proxyUrl: string = import.meta.env.VITE_APP_PROXY_URL || 
                                 import.meta.env.REACT_APP_PROXY_URL || 
                                 "";
        
        axios.get(`${proxyUrl}/api/Auth/GetAuthConfig`).then((res: any) => {
         
          let tokenRequest: any = {
            account: account,
            scopes: ["https://ABSAuthUAT.onmicrosoft.com/MyAPI/access"]
          };
          acquireToken(tokenRequest);
        });
      }
    } catch (error) {
      console.error("Error in Success component:", error);
      setIsLoading(false);
    }

    function acquireToken(tokenRequest: any) {
      instance
        .acquireTokenSilent(tokenRequest)
        .then((response: any) => {
          // Prefer accessToken over idToken for API calls
          const token = response.accessToken || response.idToken;
          
          if (token) {
            localStorage.setItem("token", token);
            const event: any = new Event("storage");
            event.key = "token";
            event.newValue = token;
            window.dispatchEvent(event);

            console.log(token,"TOKEN");
            
            console.log("Token stored:", token.substring(0, 50) + "..."); // Log first 50 chars
            console.log("Token type:", response.accessToken ? "accessToken" : "idToken");
          }

          setIsLoading(false);
          navigate("/app");
        })
        .catch((error: any) => {
          console.error("Token acquisition error:", error);
          setIsLoading(false);
        });
    }
  }, [account, instance, navigate]);

  if (isLoading) {
    return (
      <div>
        Loading...
      </div>
    );
  }

  return <div>Hi, {account?.name}</div>;
};

export default Success;