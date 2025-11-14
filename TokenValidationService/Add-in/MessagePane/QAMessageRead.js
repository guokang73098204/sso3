'use strict';
var restCallbackSupported = false;
var idToken = "";
var ewsToken = "";
var restToken = "";
var ssoToken = "";

var ssoProvider = window.localStorage.getItem("SSOProvider") || "AzureAD"; // Default to Azure AD

// Function to set target HTML file for OAuth redirects based on current environment
function setTargetHtmlFileFromEnvironment() {
    const currentPath = window.location.pathname;
    console.log(`Current path: ${currentPath}`);

    // Extract the filename from the path (e.g., "dev-GenericMessageRead.html" from "/add-in/MessagePane/dev-GenericMessageRead.html")
    const pathParts = currentPath.split('/');
    const filename = pathParts[pathParts.length - 1]; // Get the last part (the filename)

    let targetHtmlFile = "";

    if (filename && filename.toLowerCase().endsWith('.html')) {
        // Use the current filename as the target
        targetHtmlFile = filename;
        console.log(`Target HTML file extracted from current path: ${targetHtmlFile}`);
    } else {
        // Log error if we can't extract filename from path
        console.error(`Unable to retrieve the entrance message HTML file from path: ${currentPath}`);
        console.error(`Extracted filename: ${filename}`);
        // Don't set targetHtmlFile - leave it empty to indicate failure
    }

    // Store the target HTML file in localStorage for OAuth callback redirect
    localStorage.setItem("targetHtmlFile", targetHtmlFile);
    console.log(`Environment detected. Target HTML file set to: ${targetHtmlFile}`);
}

// The Office initialize function must be run each time a new page is loaded
Office.initialize = function (reason) {
    $(document).ready(async function () {
        console.log("Document ready, initializing components...");

        // Set the target HTML file for OAuth redirects based on current environment
        setTargetHtmlFileFromEnvironment();

        // The document is ready
        $("#div_message").hide();
        $("#div_region").hide();
        $("#div_idtoken_message").hide();

        if (Office.context.mailbox.restUrl !== undefined) {
            restCallbackSupported = true;
        }

        // Check if user just logged in via OKTA
        var urlParams = new URLSearchParams(window.location.search);

        if (urlParams.get("oktaLoginSuccess") === "true") {
            console.log("OKTA Login detected, calling openRegion();");

            // Remove query param from URL to avoid duplicate processing
            if (window.history && typeof window.history.replaceState === "function") {
                window.history.replaceState({}, document.title, window.location.pathname);
            } else {
                console.warn("window.history.replaceState is not available.");
            }

            // call openRegion() after short delay to ensure token is stored
            setTimeout(() => {
                openRegion();
            }, 1000); // 1-second delay to ensure token is stored
        } else {
            console.log("No OKTA login success detected, proceeding with SSO token retrieval...");
            const isOkta = urlParams.has("cid");

            if (isOkta) {
                console.log("OKTA login detected, loading organization config...");
                window.localStorage.removeItem("idToken");
                window.localStorage.setItem("SSOProvider", "OKTA"); // Set SSO provider to OKTA
                ssoProvider = "OKTA"; // Update global variable
                await loadOrgConfig();
                getSsoToken("OKTA");
            } else {
                window.localStorage.setItem("SSOProvider", "AzureAD"); // Set SSO provider to Azure AD
                ssoProvider = "AzureAD"; // Update global variable
                getSsoToken("AzureAD");
            }
        }
    });
};

async function loadOrgConfig() {
    const urlParams = new URLSearchParams(window.location.search);
    const cid = urlParams.get("cid"); // Get CID (Customer ID) from URL parameter

    // NEW: Call backend API with CID parameter
    if (!cid) {
        console.error("No CID (Customer ID) specified in URL parameters.");
        return null;
    }

    // Validate CID is a valid GUID format
    const guidRegex = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
    if (!guidRegex.test(cid)) {
        console.error("Invalid CID format. Expected GUID format (e.g., 3fa85f64-5717-4562-b3fc-2c963f66afa6)");
        return null;
    }

    const configUrl = `/api/oktaconfig/${cid}`;

    try {
        const response = await fetch(configUrl, {
            method: 'GET',
            headers: {
                'Content-Type': 'application/json',
                'Accept': 'application/json'
            }
        });

        if (!response.ok) {
            throw new Error(`Failed to load config for CID ${cid}: ${response.statusText}`);
        }

        const config = await response.json();
        console.log("Loaded organization config from database:", config);

        localStorage.setItem("oktaCid", cid);  // Store CID into local storage
        console.log("Stored oktaCid:", cid);

        setupOktaSignIn(config);
    } catch (error) {
        console.error("Error loading organization config from database:", error);
        return null;
    }
}

async function setupOktaSignIn(config) {
    if (!config.okta) {
        console.error("Missing 'okta' section in config.json");
        return;
    }

    const { clientId, domain, redirectUri } = config.okta;

    // Debug logs for OKTA configuration
    console.log("OKTA clientId:", clientId);
    console.log("OKTA domain:", domain);
    console.log("OKTA redirectUri:", redirectUri);

    if (!clientId || !domain || !redirectUri) {
        console.error("Incomplete Okta config. Expected clientId, domain, and redirectUri.");
        return;
    }

    const oktaAuth = new OktaAuth({
        issuer: `${domain}/oauth2/default`,
        clientId: clientId,
        redirectUri: redirectUri,
        scopes: ['openid', 'profile', 'email'],
        pkce: true
    });

    try {
        // Check if there's already an existing session/token
        const token = await oktaAuth.tokenManager.get('idToken');
        if (token) {
            console.log("User already signed in via OKTA:", token.claims);
            // Continue with authenticated flow
            return;
        }

        // If not authenticated, start sign-in flow
        const tokens = await oktaAuth.token.getWithRedirect({
            responseType: ['token', 'id_token']
        });

        // This line will not be reached because getWithRedirect redirects the browser
    } catch (err) {
        console.error("Error during Okta sign-in process:", err);
    }
}

function getExchangeToken() {
    Office.context.mailbox.getUserIdentityTokenAsync(function (result) {
        if (result.status === "succeeded") {
            var idToken = result.value;
            var upnEncoded = btoa(Office.context.mailbox.userProfile.emailAddress);
            window.localStorage.setItem("idToken", idToken);
            window.localStorage.setItem("upnEncoded", upnEncoded);
            checkSelectedRegion();

        } else {
            reportError("id-token", "Error retrieving ID token:" + result.error.message);
        }
    });

}

// Function to retrieve token based on selected SSO provider
function getSsoToken(provider) {
    ssoProvider = provider || ssoProvider; // Use provided provider or fallback to stored value
    window.localStorage.setItem("SSOProvider", ssoProvider); // Store the SSO provider in localStorage

    if (provider === "AzureAD") {
        getAzureAdToken();
    } else if (provider === "OKTA") {
        // Check if token already exists before calling getSsoToken()
        var storedToken = window.localStorage.getItem("idToken");
        if (!storedToken) {
            console.log("No stored OKTA token found. Starting OKTA SSO process...");
            getOktaToken();
        } else {
            console.log("OKTA Token already exists in localStorage, skipping OKTA SSO process.");
            openRegion();
        }
    } else {
        reportError("sso-token", "Invalid SSO Provider");
    }
}


// Function to retrieve Azure AD token
function getAzureAdToken() {
    if (Office.context.auth && Office.context.auth.getAccessTokenAsync !== undefined) {
        window.localStorage.removeItem("idToken");
        ssoToken = window.localStorage.getItem("idToken", ssoToken);
        if (ssoToken === "" || ssoToken === null) {
            Office.context.auth.getAccessTokenAsync(
                {
                    allowConsentPrompt: true,
                    allowSignInPrompt: true
                },
                function (result) {
                    if (result.status === "succeeded") {
                        ssoToken = result.value;
                        window.localStorage.setItem("idToken", ssoToken);
                        checkSelectedRegion();
                    } else {
                        reportError("sso-token", result.error);
                    }
                });
        } else {
            checkSelectedRegion();
        }
    } else {
        reportWarning("sso-token", "SSO token is not supported by client");
    }
}

function checkSelectedRegion() {
    var region = window.localStorage.getItem("region");
    if (region === null || region === "" || region === undefined) {

        console.log("No region selected");
        $("#div_region").show();
        $("#div_message").hide();
    }
    else {
        console.log("Region selected: " + region);
        $("#div_message").show();
        $("#div_region").hide();
        openExchangeSsoQAPersonalArchive();

    }
}


// Function to retrieve Okta token
async function getOktaToken() {

    const urlParams = new URLSearchParams(window.location.search);
    const cid = urlParams.get("cid"); // Get CID (Customer ID) from URL parameter

    if (!cid) {
        console.error("No CID (Customer ID) specified in URL parameters.");
        return;
    }

    // NEW: Load customer-specific configuration from database via API
    const configUrl = `/api/oktaconfig/${cid}`;
    const response = await fetch(configUrl, {
        method: 'GET',
        headers: {
            'Content-Type': 'application/json',
            'Accept': 'application/json'
        }
    });

    if (!response.ok) {
        console.error(`Failed to load OKTA config: ${response.statusText}`);
        return;
    }

    const config = await response.json();
    console.log("Loaded OKTA config for token generation:", config);

    // Store the organization info in localStorage BEFORE redirecting
    localStorage.setItem("oktaCid", cid);
    console.log("Stored oktaCid:", cid);

    const { clientId, domain, redirectUri } = config.okta || {};

    // Generate a secure random code verifier
    var codeVerifier = generateCodeVerifier();
    localStorage.setItem("codeVerifier", codeVerifier);

    // Generate random state and nonce for security
    var state = generateRandomString(32);
    var nonce = generateRandomString(32);

    // Store state and nonce in sessionStorage for validation
    sessionStorage.setItem("oktaState", state);
    sessionStorage.setItem("oktaNonce", nonce);
    console.log("Generated and stored state:", state);
    console.log("Generated and stored nonce:", nonce);

    // Create a code challenge using SHA-256
    var codeChallenge = await generateCodeChallenge(codeVerifier);

    // Construct OKTA authorization URL
    var authUrl = `${domain}/oauth2/default/v1/authorize?client_id=${clientId}`
        + `&response_type=code`
        + `&scope=openid profile email`
        + `&redirect_uri=${encodeURIComponent(redirectUri)}`
        + `&state=${state}`
        + `&nonce=${nonce}`
        + `&code_challenge=${codeChallenge}`
        + `&code_challenge_method=S256`
        + `&prompt=login`;  // Ensures OKTA always asks for credentials

    // Debug: Show what's in localStorage before redirect
    console.log("Before OKTA redirect - localStorage contents:");
    console.log("oktaCid:", localStorage.getItem("oktaCid"));
    console.log("codeVerifier:", localStorage.getItem("codeVerifier"));

    // Redirect to OKTA login
    window.location.href = authUrl;
}

// Function to generate a random string for state and nonce
function generateRandomString(length = 32) {
    const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
    let result = '';
    const array = new Uint8Array(length);
    window.crypto.getRandomValues(array);

    for (let i = 0; i < length; i++) {
        result += chars.charAt(array[i] % chars.length);
    }
    return result;
}

// Function to generate a random code verifier (43-128 chars)
function generateCodeVerifier() {
    var array = new Uint8Array(32);
    window.crypto.getRandomValues(array);
    return btoa(String.fromCharCode.apply(null, array))
        .replace(/\+/g, "-").replace(/\//g, "_").replace(/=/g, "");
}

// Function to generate a SHA-256 code challenge
async function generateCodeChallenge(verifier) {
    const encoder = new TextEncoder();
    const data = encoder.encode(verifier);
    const digest = await window.crypto.subtle.digest("SHA-256", data);
    return btoa(String.fromCharCode.apply(null, new Uint8Array(digest)))
        .replace(/\+/g, "-").replace(/\//g, "_").replace(/=/g, "");
}

function openRegion() {
    $("#div_message").show();
    openExchangeSsoPersonalArchive();
}

function openExchangeSsoPersonalArchive() {
    var idToken = window.localStorage.getItem("idToken");
    if (idToken === null) {
        getSsoToken();
    } else {
        var xhr = new XMLHttpRequest;

        //var urlapi = "https://localhost:44343/api/jwt/";
        //var url = "https://localhost:44343?eToken=";

        var urlapi = "https://personal.qa.archivecloud.net/api/jwt";
        var url = "https://personal.qa.archivecloud.net?eToken=";
        xhr.open("GET", urlapi, true);
        xhr.setRequestHeader('X-Requested-With', 'XMLHttpRequest');
        xhr.setRequestHeader('Access-Control-Allow-Origin', '*');

        //Old PA
        //var urlapi = "https://localhost:44338/api/jwt";
        //var url = "https://localhost:44338/Views/Regular/Login.aspx?eToken=";
        //xhr.open("POST", urlapi, true)

        xhr.onreadystatechange = function () {
            if (xhr.readyState === 4 && xhr.status === 200) {
                window.open(url + xhr.responseText);
            }
        }

        xhr.setRequestHeader("Content-Type", "application/json");
        xhr.setRequestHeader('Authorization', 'Bearer ' + idToken);
        xhr.send();
    }
};

function RefreshSsoToken() {
    if (ssoProvider === "AzureAD") {
        getAzureAdTokenForRefresh();
    } else if (ssoProvider === "OKTA") {
        var storedToken = window.localStorage.getItem("idToken");
        if (!storedToken) {
            console.log("No stored OKTA token found. Starting OKTA SSO process from Refresh...");
            getOktaToken(); // This will redirect and re-authenticate
        } else {
            console.log("OKTA Token already exists in localStorage, opening Personal Archive...");
            openExchangeSsoPersonalArchive();
        }
    } else {
        reportError("sso-token", "Invalid SSO Provider during Refresh");
    }
}

function getAzureAdTokenForRefresh() {
    if (Office.context.auth && Office.context.auth.getAccessTokenAsync !== undefined) {
        window.localStorage.removeItem("idToken");
        Office.context.auth.getAccessTokenAsync(
            {
                allowConsentPrompt: true,
                allowSignInPrompt: true
            },
            function (result) {
                if (result.status === "succeeded") {
                    ssoToken = result.value;
                    window.localStorage.setItem("idToken", ssoToken);
                    openExchangeSsoPersonalArchive();
                } else {
                    reportError("sso-token", result.error);
                }
            });
    } else {
        reportWarning("sso-token", "SSO token is not supported by client during refresh");
    }
}

function reportError(target, errorMsg) {
    $("#" + target).text(JSON.stringify(errorMsg, null, 2));
    $("#" + target).parent().addClass("ms-bgColor-error");
    $("#" + target).parent().siblings(".ms-Toggle").hide();
}

function showIdToken(parseToken) {
    var idToken = window.localStorage.getItem("idToken");
    if (parseToken) {
        $("#id-token").text(JSON.stringify(decodeToken(idToken), null, 2));
    } else {
        $("#id-token").text(idToken);
    }
}

function showContent(content) {
    $("#id-token").text(content);
}

function reOpenExchangeSsoPersonalArchive() {
    RefreshSsoToken();
};

function setRegion() {

    var selectedRegion = $("#region").val();
    window.localStorage.setItem("region", selectedRegion);
    $("#div_region").hide();
    $("#div_message").show();
    openExchangeSsoQAPersonalArchive();

};

function openExchangeSsoQAPersonalArchive() {
    var region = window.localStorage.getItem("region");
    var idToken = window.localStorage.getItem("idToken");
    if (idToken === null) {
        getSsoToken();
    } else {
        var urlapi = "";
        var url = "";
        var xhr = new XMLHttpRequest;
      
        if (region === "Americas") {
            urlapi = "https://personal.qa.archivecloud.net/api/jwt";
            url = "https://personal.qa.archivecloud.net?eToken=";

        } else if (region === "Europe") {
            urlapi = "https://personal.pre.archivecloud.net/api/jwt";
            url = "https://personal.pre.archivecloud.net?eToken=";

        } else if (region === "UPSStore") {
            urlapi = "https://personal.dev.archivecloud.net/api/jwt";
            url = "https://personal.pre.archivecloud.net?eToken=";

        } else if (region === "Test") {
            urlapi = "https://localhost:44343/api/jwt/";
            url = "https://localhost:44343?eToken=";
        }
        xhr.open("GET", urlapi, true);
        xhr.setRequestHeader('X-Requested-With', 'XMLHttpRequest');
        xhr.setRequestHeader('Access-Control-Allow-Origin', '*');


        //Old PA
        //if (region === "Americas") {
        //    urlapi = "https://personal.qa.archivecloud.net/api/jwt";
        //    url = "https://personal.qa.archivecloud.net/Views/Regular/Login.aspx?eToken=";

        //} else if (region === "Europe") {
        //    urlapi = "https://personal.pre.archivecloud.net/api/jwt";
        //    url = "https://personal.pre.archivecloud.net/Views/Regular/Login.aspx?eToken=";

        //} else if (region === "UPSStore") {
        //    urlapi = "https://evcfrtdevpersonal.ges.veritas.com/api/jwt";
        //    url = "https://evcfrtdevpersonal.ges.veritas.com/Views/Regular/Login.aspx?eToken=";

        //} else if (region === "Test") {
        //    urlapi = "http://localhost:28160/api/jwt";
        //    url = "http://localhost:28160/Views/Regular/Login.aspx?eToken=";
        //}
        //xhr.open("POST", urlapi, true);

       
        xhr.onreadystatechange = function () {
            if (xhr.readyState === 4 && xhr.status === 200) {

                window.open(url + xhr.responseText);
            }
        }
      
        xhr.setRequestHeader("Content-Type", "application/json");
        xhr.setRequestHeader('Authorization', 'Bearer ' + idToken);
        xhr.send();

    }

};

function reOpenExchangeSsoQAPersonalArchive() {
        RefreshSsoToken();
};


function resetSettings() {
    //window.localStorage.removeItem("idToken");
    document.getElementById("region").value = window.localStorage.getItem("region");
    $("#div_region").show();
    $("#div_message").hide();

};

function getWebAppAddInHost() {
    var region = window.localStorage.getItem("region");
    if (region === "Americas") {
        return 'https://auth.mia.archivecloud.net:10443/add-in/MessagePane/MessageRead.html';
    } else if (region === "Europe") {
        return 'https://upsautheu.liveoffice.com:10443/add-in/MessagePane/MessageRead.html';
    } else if (region === "UPSStore") {
        return 'https://auth.mia.archivecloud.net:10443/add-in/MessagePane/MessageRead.html';
    } else if (region === "Test") {
       return 'https://auth.mia.archivecloud.net:10443/add-in/MessagePane/MessageRead.html';
    }

}

function getQAWebAppAddInHost() {
    var region = window.localStorage.getItem("region");
    if (region === "Americas") {
        return 'https://auth.qa.archivecloud.net:10443/add-in/MessagePane/MessageRead.html';
    } else if (region === "Europe") {
        return 'https://auth.pre.archivecloud.net:10443/add-in/MessagePane/MessageRead.html';
    } else if (region === "UPSStore") {
        return 'https://auth.dev.archivecloud.net:10443/add-in/MessagePane/MessageRead.html';
    } else if (region === "Test") {
        return 'https://localhost:44359/add-in/MessagePane/MessageRead.html';
    }

}

