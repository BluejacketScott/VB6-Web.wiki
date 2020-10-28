VB6-Web comes with a few authenticators out-of-the-box and you can [create your own](https://github.com/BluejacketSoftware/VB6-Web/wiki/Implementing-your-own-IAuthenticator)

## Set up an existing authenticator
(Make sure the desired authenticator class is included in the project)
```VB.net
Dim Client As New WebClient

' Create a new IAuthenticator implementation
Dim Auth As New ...Authenticator
' Setup authenticator...

' Attach the authenticator to the client
Set Client.Authenticator = Auth
```

## HTTP Basic Authenticator
This is the standard Username + Password flow.

Note: The Username and Password are encoded, but not encrypted so https must be used when accessing services for the transmission to be secure

```VB.net
Dim Auth As New HttpBasicAuthenticator
Auth.Setup _
    Username:="Your username", _
    Password:="Your password"
```

## OAuth 1.0
This is the standard [OAuth 1.0 flow](http://oauth.net/core/1.0/), using a Consumer key and secret, and Token key and secret to authorize requests.

```VB.net
Dim Auth As new OAuth1Authenticator
Auth.Setup _
    ConsumerKey:="Your consumer key", _
    ConsumerSecret:="Your consumer secret", _
    Token:="Your token", _
    TokenSecret:="Your token secret", _
    Realm:="Optional realm"
```

## OAuth 2.0 - Client-credentials flow
Currently VB6-Web supports only the client-credentials flow of OAuth 2.0. 

Notes:
- This authenticator was developed specifically for Salesforce implementation, so it may not be compatible with other APIs that implement OAuth 2.0.
- The Username and Password are encoded, but not encrypted so https must be used when accessing services for the transmission to be secure

```VB.net
Dim Auth As new OAuth2Authenticator
Auth.Setup _
    ClientId:="Your client id", _
    ClientSecret:="Your client secret", _
    Username:="Your username", _
    Password:="Your password"
```

Can't find an authenticator that meets your needs? Create your own! Check out the [Implementing your own IAuthenticator](https://github.com/BluejacketSoftware/VB6-Web/wiki/Implementing-your-own-IAuthenticator) example for details.