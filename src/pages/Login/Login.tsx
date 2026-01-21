import React, { useState, useEffect, useRef } from "react";
import { useMsal } from "@azure/msal-react";
import { useNavigate } from "react-router-dom";
import ABSLogo from "../../assets/images/ABSLogo.svg";
import * as accountService from "../../service/LoginService";

// Define loginRequest with scopes
const loginRequest = {
  scopes: ["openid", "profile", "email"],
};

const Login: React.FC = () => {
  const { instance, accounts } = useMsal();
  const navigate = useNavigate();
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [rememberMe, setRememberMe] = useState(false);
  const [showPassword, setShowPassword] = useState(false);
  const [loading, setLoading] = useState(false);
  const [showerror, setShowError] = useState(false);
  const [responseMsg, setResponseMsg] = useState("");
  const hasProcessedRedirect = useRef(false);

  // Handle redirect response ONLY when returning from Microsoft
  useEffect(() => {
    if (hasProcessedRedirect.current) return;
    
    const hasRedirectParams = window.location.hash || window.location.search.includes("code=");
    if (!hasRedirectParams) {
      return;
    }

    hasProcessedRedirect.current = true;
    
    const handleRedirect = async () => {
      try {
        const response = await instance.handleRedirectPromise();
        
        if (response && response.account) {          
          try {
            const tokenResponse = await instance.acquireTokenSilent({
              ...loginRequest,
              account: response.account,
            });

            if (tokenResponse.accessToken) {
              localStorage.setItem("token", tokenResponse.accessToken);
              localStorage.setItem("user", JSON.stringify(response.account));
              navigate("/app", { replace: true });
            }
          } catch (tokenError: any) {
            console.error("Token acquisition error:", tokenError);            
            setResponseMsg("Failed to get access token. Please try again.")
          }
        }
      } catch (error: any) {
        if (error.errorCode && error.errorCode !== "interaction_in_progress") {
          console.error("Redirect handling error:", error);
        }
      }
    };

    handleRedirect();
  }, [instance, navigate]);

  // REMOVED: Automatic redirect for logged-in users
  // This was causing automatic redirect to /app when visiting localhost:55557
  // If you want to keep this behavior, uncomment below:
  // useEffect(() => {
  //   if (accounts.length > 0) {
  //     navigate("/app", { replace: true });
  //   }
  // }, [accounts.length, navigate]);

  // Check if email ends with @eagle.org (corp user)
  const isCorpUser = (email: string): boolean => {
    return email.toLowerCase().endsWith("@eagle.org");
  };

  // NEXT button - Redirect to Microsoft login page
  const handleNext = async () => {
    if (!email) {
      setShowError(true);      
      return;
    }
    setShowError(false);
    if (isCorpUser(email)) {
      
      try {
        await instance.loginRedirect({
          ...loginRequest,
          loginHint: email,
        });
      } catch (error: any) {
        console.error("Error calling loginRedirect:", error);

        setResponseMsg(`Failed to redirect: ${error.message || error.errorCode || "Unknown error"}`);
      }
    } else {
      // Regular user - show password field
      setShowPassword(true);
    }
  };

  const handleLogin = async () => {
    if (!password) {
      //alert("Please enter password");
      setShowError(true);
      return;
    }
    setShowError(false);
    setLoading(true);
    try {
      const response = await accountService.login({
        email,
        password,
        rememberMe,
      });

      if (response.data?.token) {
        localStorage.setItem("token", response.data.token);
      }
      
      if (response.data?.user) {
        localStorage.setItem("user", JSON.stringify(response.data.user));
      }

      navigate("/app", { replace: true });
    } catch (err: any) {
      const errorMessage = err?.response?.data?.message || 
                          err?.response?.data?.error ||
                          "Invalid login credentials";
      //alert(errorMessage);
      setResponseMsg(errorMessage);
    } finally {
      setLoading(false);
    }
  };

  // REQUEST ACCESS button
  const handleRequestAccess = async () => {
    if (!email) {
      setShowError(true);
      return;
    }
  
    setShowError(false);
    setLoading(true);
    try {
      //await accountService.requestAccess(formdata);
      const response = await accountService.requestAccess({ email: email.trim() });
      
     if (response.status === 200 || response.status === 201) {
        setResponseMsg("An e-mail requesting access was sent successfully.");
        setEmail(""); // Clear email after successful request
      } else {
        setResponseMsg("Request sent, but received unexpected response.");
      }
    } catch (err: any) {
      const errorMessage = err?.response?.data?.message || 
                          err?.response?.data?.error ||
                          "Failed to send request";
      setResponseMsg(errorMessage);
    } finally {
      setLoading(false);
    }
  };

  // Handle Enter key in email field
  const handleEmailKeyPress = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === "Enter" && !loading) {
      handleNext();
    }
  };

  // Handle Enter key in password field
  const handlePasswordKeyPress = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === "Enter" && password && !loading) {
      handleLogin();
    }
  };

  return (
    <div className="login-wrapper">
      <div className="login-container">
        <img src={ABSLogo} className="login-logo" alt="CAP" />
        <h3 className="login-title">
          Condition Assessment Program (CAP)
        </h3>

        <div className="form-group">
          <label>Email</label>
          <input
            className="form-control"
            type="email"
            value={email}
            onChange={(e) => setEmail(e.target.value)}
            onKeyPress={handleEmailKeyPress}
            disabled={loading}
            autoComplete="email"
          />

           {(showerror && (!email || email == "")) ?
     <div><label style={{ color: 'red' }}> Please enter email</label></div> :
     <></>
 }
        </div>

        {!showPassword && (
          <div className="button-row">
            <button
              className="btn btn-outline-dark"
              onClick={handleRequestAccess}
              disabled={loading}
            >
              Request Access
            </button>
            <button
              className="btn btn-primary"
              onClick={handleNext}
              disabled={loading}
            >
              Next
            </button>
          </div>
        )}

        {showPassword && (
          <>
            <div className="form-group">
              <label>Password</label>
              <input
                type="password"
                className="form-control"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                onKeyPress={handlePasswordKeyPress}
                disabled={loading}
                autoComplete="current-password"
              />
            </div>
            <div className="form-group">
              <label>
                <input
                  type="checkbox"
                  checked={rememberMe}
                  onChange={(e) => setRememberMe(e.target.checked)}
                  disabled={loading}
                />
                Remember Me
              </label>
            </div>
            <button
              className="btn btn-primary"
              onClick={handleLogin}
              disabled={loading || !password}
            >
              
               {(showerror && (!password || password == "")) ?
              <div><label style={{ color: 'red' }}>Please enter password</label></div> :
              <></>
              }
              {loading ? "Logging in..." : "Log In"}
            </button>
          </>
        )}
        {responseMsg};
      </div>
    </div>
  );
};

export default Login;