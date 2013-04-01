If the built-in authenticators don't meet your needs, you can create your own. Here's an example of how I set up a new authenticator for Twitter's Application-only authentication in their new V1.1 REST API.

### Create IAuthenticator Implementation

1. Add a new class to the project and set the class name in the Properties (e.g. TwitterAuthenticator)
2. At the top of the class, add `Implements IAuthenticator`
3. In the scope dropdown above the code area, initially says (General), select IAuthenticator
4. In the function dropdown next to scope, select BeforeExecute and then HttpOpen to add the implementation code to the file for both Interface methods

At this point, code should look like this:
```VB
Implements IAuthenticator

Private Sub IAuthenticator_BeforeExecute(...)
End Sub

Private Sub IAuthenticator_HttpOpen(...)
End Sub
```

`IAuthenticator_BeforeExecute(Request As RestRequest)` 

Used to add any required fields to the `Request` before it is executed

```VB
IAuthenticator_HttpOpen( _
    http As MSXML2.IXMLHTTPRequest, _
    Request As RestRequest, _
    BaseUrl As String, _
    Optional useAsync As Boolean = False)
```
Used to open the given http request, making any necessary modifications

### Define Setup function

Based on the [Twitter Documentation](https://dev.twitter.com/docs/auth/application-only-auth), the Consumer Key and Consumer Secret are needed to get a bearer token and it is customary to define this in a `Setup()` method for the class

```VB
Public ConsumerKey As String
Public ConsumerSecret As String

Public Sub Setup(ConsumerKey As String, ConsumerSecret As String)
    Me.ConsumerKey = ConsumerKey
    Me.ConsumerSecret = ConsumerSecret
End Sub
```

### Define HttpOpen()

If any changes need to be made in how the http request is opened, they can be made here.

Standard open code:
```VB
Private Sub IAuthenticator_HttpOpen(http As MSXML2.IXMLHTTPRequest, Request As RestRequest, BaseUrl As String, Optional useAsync As Boolean = False)
    ' Perform standard http open
    Call http.Open(Request.MethodName(), Request.FullUrl(BaseUrl), useAsync)
End Sub
```

Example of modified open code (from `HttpBasicAuthenticator` class)
```VB
Private Sub IAuthenticator_HttpOpen(http As MSXML2.IXMLHTTPRequest, Request As RestRequest, BaseUrl As String, Optional useAsync As Boolean = False)
    ' Use http open with username and password values set
    Call http.Open(Request.MethodName(), Request.FullUrl(BaseUrl), useAsync, Me.Username, Me.Password)
End Sub
```

In this example class, the standard http open will be used

### Define BeforeExecute()

The `BeforeExecute` function is used to add fields to the `Request`. `Request` is passed in `ByRef` so fields can be added directly. (Leave function empty to pass through `Request` unmodified)

In this example, we are going to request a bearer token and then attach it as an Authorization header to the request.

```VB
Private Sub IAuthenticator_BeforeExecute(Request As RestRequest)
    On Error GoTo ErrorHandling
    
    ' Create new client and request to retrieve bearer token
    ' TODO: Cache bearer token between requests
    Dim Client As New RestClient
    Client.BaseUrl = "https://api.twitter.com/"
    
    Dim TokenRequest As New RestRequest
    TokenRequest.Resource = "oauth2/token"
    TokenRequest.Method = httpPOST
    
    ' Based on documentation:
    ' 1. Pass in Base64 encoded ConsumerKey and ConsumerSecret
    ' 2. include grant_type in body
    ' 3. Set content-type as form-urlencoded
    TokenRequest.AddHeader "Authorization", _
        "Basic " & RestHelpers.EncodeStringToBase64(Me.ConsumerKey & ":" & Me.ConsumerSecret)
    TokenRequest.AddBodyString "grant_type=client_credentials"
    TokenRequest.ContentType = "application/x-www-form-urlencoded;charset=UTF-8"
    
    Dim Response As RestResponse
    Set Response = Client.Execute(TokenRequest)
    
    ' Add token as authorization header if successful, otherwise throw error
    If Response.StatusCode = Ok Then
        Request.AddHeader "Authorization", "Bearer " & Response.Data("access_token")
    Else
        Err.Raise vbObjectError + Response.StatusCode, _
            Description:="Failed to load Bearer Token: " & Response.StatusCode & " - " & Response.Content
    End If
    
ErrorHandling:
    
    ' Clean up
    If Not Client Is Nothing Then Set Client = Nothing
    If Not TokenRequest Is Nothing Then Set TokenRequest = Nothing
    If Not Response Is Nothing Then Set Response = Nothing
    
    If Err.Number <> 0 Then
        ' Rethrow error
        Err.Raise Err.Number, Description:=Err.Description
    End If
End Sub
```

That's it! (Yes, it is a lot, but now you can use whatever authentication scheme you please)

### Use the new authenticator

```VB
Dim Twitter As New RestClient
Dim Auth As New TwitterAuthenticator
Auth.Setup _
    ConsumerKey:="Your consumer key", _
    ConsumerSecret:="Your consumer secret"
Set Twitter.Authenticator = Auth
```
