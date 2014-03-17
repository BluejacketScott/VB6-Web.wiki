If the built-in authenticators don't meet your needs, you can create your own. Here's an example of how I set up a new authenticator for Twitter's Application-only authentication in their new V1.1 REST API.

### Create IAuthenticator Implementation

1. Import the `EmptyAuthenticator` class to your project and rename it to your desired class name.

If using this method does not work for you case, the following steps can be used to manually create an IAuthenticator implementation:

1. Add a new class to the project and set the class name in the Properties (e.g. TwitterAuthenticator)
2. At the top of the class, add `Implements IAuthenticator`
3. In the scope dropdown above the code area, initially says (General), select IAuthenticator
4. In the function dropdown next to scope, select BeforeExecute, AfterExecute, and then HttpOpen to add the implementation code to the file for both Interface methods
5. Define a `Setup` function to define any necessary variables (Optional, see below)
6. Implement `HttpOpen` (see below)
7. Implement `BeforeExecute` (see below)
8. Implement `AfterExecute` (see below)

```VB
Implements IAuthenticator

Public Sub Setup()
    
End Sub

Private Sub IAuthenticator_BeforeExecute(_
    ByVal Client As RestClient, ByRef Request As RestRequest)
    
End Sub

Private Sub IAuthenticator_AfterExecute(_
    ByVal Client As RestClient, ByVal Request As RestRequest, ByRef Response As RestResponse)

End Sub

Private Sub IAuthenticator_HttpOpen(_
    ByRef Http As Object, ByVal Client As RestClient, ByRef Request As RestRequest, BaseUrl As String, _
    Optional UseAsync As Boolean = False)
    
End Sub
```

### About This Example

Twitter's Application-only authentication uses a variant of OAuth 2 Client Credentials flow where an application is granted access with a unique token that will be included with each request. The following flow is used to get a token and then authenticate requests:

1. Request token: POST Consumer Key and Consumer Secret using Basic authentication and Twitter's specified request info to `https://api.twitter.com/oauth2/token` to receive token
2.  Include the token in the header of each API request
    Authorization: Bearer {token}

[Twitter Documentation](https://dev.twitter.com/docs/auth/application-only-auth)

### Define Setup function

The `Setup` function is a convention used to define any user-specific variables needed for authentication. The Consumer Key and Consumer Secret are needed to get a bearer token so these will be passed in and stored during setup.

```VB
Public ConsumerKey As String
Public ConsumerSecret As String

Public Sub Setup(ConsumerKey As String, ConsumerSecret As String)
    Me.ConsumerKey = ConsumerKey
    Me.ConsumerSecret = ConsumerSecret
End Sub
```

### Define HttpOpen()

If any changes need to be made in how the http request is opened, they can be made here. This Authenticator will use the standard http.Open procedure, but check out the `HttpBasicAuthenticator` class for an example of modifying this HttpOpen code.

```VB
Private Sub IAuthenticator_HttpOpen( _
    ByRef Http As Object, ByVal Client As RestClient, ByRef Request As RestRequest, BaseUrl As String, _
    Optional UseAsync As Boolean = False)
    
    ' Perform standard http open
    Call http.Open(Request.MethodName(), Request.FullUrl(BaseUrl), UseAsync)
End Sub
```

### Define BeforeExecute()

The `BeforeExecute` function is used to add fields to the `Request` before it is executed. Examples include adding parameters to the querystring, adding headers to the request, or updating the resource to point to a secure route. `Request` is passed in `ByRef` so fields can be added directly and leave the `BeforeExecute` function empty to pass through the `Request` unmodified)

In this example, we are going to request a bearer token and then attach it as an Authorization header to the request.

#### Define the Token Request
```VB
Private Function TokenRequest() As RestRequest
    Set TokenRequest = New RestRequest
    TokenRequest.Resource = "oauth2/token"
    TokenRequest.Method = httpPOST
    
    ' Based on documentation:
    ' 1. Pass in Base64 encoded ConsumerKey and ConsumerSecret
    TokenRequest.AddHeader "Authorization", _
        "Basic " & RestHelpers.EncodeStringToBase64(Me.ConsumerKey & ":" & Me.ConsumerSecret)

    ' 2. include grant_type in body
    TokenRequest.AddBodyString "grant_type=client_credentials"

    ' 3. Set content-type as form-urlencoded
    TokenRequest.ContentType = "application/x-www-form-urlencoded;charset=UTF-8"
End Function
```

#### Get a Token
```VB
Public Property Get Token() As String
    On Error GoTo CleanUp

    Dim Client As New RestClient
    Dim Response As RestResponse

    Client.BaseUrl = "https://api.twitter.com/"    
    Set Response = Client.Execute(TokenRequest)
        
    ' Return token if successful, otherwise throw error
    If Response.StatusCode = Ok Then
        ' TODO Cache token between requests
        Token = Response.Data("access_token")
    Else
        Err.Raise vbObjectError + Response.StatusCode, _
            Description:="Failed to load Bearer Token: " & _
                Response.StatusCode & " - " & Response.Content
    End If
    
CleanUp:

    If Not Client Is Nothing Then Set Client = Nothing
    If Not Response Is Nothing Then Set Response = Nothing
    
    ' Rethrow error
    If Err.Number <> 0 Then Err.Raise Err.Number, Description:=Err.Description
End Property
```

#### Add Token to Header
```VB
Private Sub IAuthenticator_BeforeExecute(_
    ByVal Client As RestClient, ByRef Request As RestRequest)

    Request.AddHeader "Authorization", "Bearer " & Me.Token
End Sub
```

That's it! Now you can use whatever authentication scheme you please, although the main ones (Basic and OAuth 1) have already been created and can be found in the authenticators/ directory. The `TwitterAuthenticator` created here is located there and includes small changes to cache the token between requests.

### Define AfterExecute()

The `AfterExecute` function is used to handle Unauthorized or Forbidden responses and retry with added credentials or other behavior.

In this example, no after execute behavior is needed and the method is left blank

```VB
Private Sub IAuthenticator_AfterExecute(_
    ByVal Client As RestClient, ByVal Request As RestRequest, ByRef Response As RestResponse)

End Sub
```

### Finally, use the new authenticator

```VB
Dim Twitter As New RestClient
Dim Auth As New TwitterAuthenticator
Auth.Setup _
    ConsumerKey:="Your consumer key", _
    ConsumerSecret:="Your consumer secret"
Set Twitter.Authenticator = Auth
```