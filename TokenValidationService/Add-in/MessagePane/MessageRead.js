


'use strict';
var restCallbackSupported = false;
var idToken = "";
var ewsToken = "";
var restToken = "";
var ssoToken = "";
// The Office initialize function must be run each time a new page is loaded
Office.initialize = function (reason) {
    $(document).ready(function () {
        // The document is ready
        $("#div_message").hide();
        $("#div_region").hide();
        $("#div_idtoken_message").hide();

        if (Office.context.mailbox.restUrl !== undefined) {
            restCallbackSupported = true;
        }
        getSsoToken();

    });
};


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

function getSsoToken() {

    // Get SSO token
    if (Office.context.auth && Office.context.auth.getAccessTokenAsync !== undefined) {

        window.localStorage.removeItem("idToken");
        ssoToken = window.localStorage.getItem("idToken", ssoToken);
        if (ssoToken == '' || ssoToken == null) {
            Office.context.auth.getAccessTokenAsync(
                {
                    allowConsentPrompt: true,
                    allowSignInPrompt: true
                },
                function (result) {
                    if (result.status == "succeeded") {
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

function RefreshSsoToken() {

    // Get SSO token
    if (Office.context.auth && Office.context.auth.getAccessTokenAsync !== undefined) {

        window.localStorage.removeItem("idToken");
        ssoToken = window.localStorage.getItem("idToken", ssoToken);
        if (ssoToken == '' || ssoToken == null) {
            Office.context.auth.getAccessTokenAsync(
                {
                    allowConsentPrompt: true,
                    allowSignInPrompt: true
                },
                function (result) {
                    if (result.status == "succeeded") {
                        ssoToken = result.value;
                        window.localStorage.setItem("idToken", ssoToken);
                        openExchangeSsoPersonalArchive();

                    } else {
                        reportError("sso-token", result.error);
                    }
                });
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
        openExchangeSsoPersonalArchive();        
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

function setRegion() {

    var selectedRegion = $("#region").val();
    window.localStorage.setItem("region", selectedRegion);
    $("#div_region").hide();
    $("#div_message").show();
    openExchangeSsoPersonalArchive();
 };

function openExchangeSsoPersonalArchive() {

    var region = window.localStorage.getItem("region");
    var idToken = window.localStorage.getItem("idToken");
    if (idToken === null) {
        getSsoToken();
    } else {
        var urlapi = "";
        var url = "";
        var xhr = new XMLHttpRequest;

        if (region === "Americas") {
            urlapi = "https://upsarchive.liveoffice.com/api/jwt";
            url = "https://upsarchive.liveoffice.com?eToken=";

        } else if (region === "Europe") {
            urlapi = "https://upsarchive.archivesuite.com/api/jwt";
            url = "https://upsarchive.archivesuite.com?eToken=";

        } else if (region === "UPSStore") {
            urlapi = "https://upsarchive.liveoffice.com/api/jwt";
            url = "https://upsarchive.liveoffice.com?eToken=";;

        } else if (region === "Test") {
            urlapi = "https://upsarchive.liveoffice.com/api/jwt";
            url = "https://upsarchive.liveoffice.com?eToken=";
        }
        xhr.open("GET", urlapi, true);
        xhr.setRequestHeader('X-Requested-With', 'XMLHttpRequest');
        //xhr.setRequestHeader('Access-Control-Allow-Origin', '*');


        //Old PA 
        //if (region === "Americas") {
        //    urlapi = "https://upsarchive.liveoffice.com/api/jwt";
        //    url="https://upsarchive.liveoffice.com/Views/Regular/Login.aspx?eToken=";

        //} else if (region === "Europe") {
        //    urlapi = "https://upsarchive.archivesuite.com/api/jwt";
        //    url = "https://upsarchive.archivesuite.com/Views/Regular/Login.aspx?eToken=";

        //} else if (region === "UPSStore") {
        //    urlapi = "https://upsarchive.liveoffice.com/api/jwt";
        //    url = "https://upsarchive.liveoffice.com/Views/Regular/Login.aspx?eToken=";

        //} else if (region === "Test") {
        //    urlapi = "https://upsarchive.liveoffice.com/api/jwt";
        //    url = "https://upsarchive.liveoffice.com/Views/Regular/Login.aspx?eToken=";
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

function reOpenExchangeSsoPersonalArchive() {
    RefreshSsoToken();

};

function resetSettings() {
    window.localStorage.removeItem("idToken");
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