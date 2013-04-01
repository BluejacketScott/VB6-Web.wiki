Excel-REST comes with 3 authenticators out-of-the-box: HTTP Basic, OAuth1, and OAuth2 Client-Credentials flow and you can [create your own](https://github.com/timhall/Excel-REST/wiki/Implementing-your-own-IAuthenticator)

## Set up an existing authenticator
(Make sure the desired authenticator class is included in the project)
```VB
Dim Client As New RestClient

' Create a new IAuthenticator implementation
Dim Auth As New HttpBasicAuthenticator
' Setup authenticator...

' Attach the authenticator to the client
Set Client.Authenticator = Auth
```

## HTTP Basic Authenticator
This is the standard Username + Password flow.

Note: The Username and Password are encoded, but not encrypted so https must be used when accessing services for the transmission to be secure

```VB
Dim Auth As New HttpBasicAuthenticator
Auth.Setup _
    Username:="Your username", _
    Password:="Your password"
```

## OAuth 1.0
This is the standard [OAuth 1.0 flow](http://oauth.net/core/1.0/), using a Consumer key and secret, and Token key and secret to authorize requests.

```VB
Dim Auth As new OAuth1Authenticator
Auth.Setup _
    ConsumerKey:="Your consumer key", _
    ConsumerSecret:="Your consumer secret", _
    Token:="Your token", _
    TokenSecret:="Your token secret", _
    Realm:="Optional realm"
```

## OAuth 2.0 - Client-credentials flow
Excel-REST cannot open a browser in order for users to authorize the app, so only the client-credentials flow of OAuth 2.0 is supported. 

Notes:
- This authenticator was developed specifically for Salesforce implementation, so it may not be compatible with other APIs that implement OAuth 2.
- The Username and Password are encoded, but not encrypted so https must be used when accessing services for the transmission to be secure

```VB
Dim Auth As new OAuth2Authenticator
Auth.Setup _
    ClientId:="Your client id", _
    ClientSecret:="Your client secret", _
    Username:="Your username", _
    Password:="Your password"
```

Can't find an authenticator that meets your needs? Create your own! Check out the [Implementing your own IAuthenticator](https://github.com/timhall/Excel-REST/wiki/Implementing-your-own-IAuthenticator) example for details.