## Example

```VB
Dim Client As New RestClient
Client.BaseUrl = "https://www.website.com/api"

Dim Request As New RestRequest
' ... setup Request

Dim Response As RestResponse
Set Response = Client.Execute(Request)

' Perform simple GET or POST directly with helpers
Set Response = Client.GetJSON("route/...")
' -> GET https://www.website.com/api/route/...

Dim Body As New Dictionary
' ... setup Body
Set Response = Client.PostJSON("route/...", Body)
' -> POST https://www.website.com/api/route/...
```

### BaseUrl

`String` Base url to append all request resources to

```VB
Client.BaseUrl = "https://www.website.com/api"
```

### Execute

`Execute(Request {RestRequest}) -> {RestResponse}` Execute a request synchronously and return the response

```VB
Dim Response As RestResponse
Set Response = Client.Execute(Request)
```

### ExecuteAsync

`ExecuteAsync(Request {RestRequest}, Callback {String}, [CallbackArgs] {Variant})` Execute a request asynchronously, passing the response and any given arguments to the callback function

```VB
Sub MakeRequest()
  Client.ExecuteAsync Request, "SimpleCallback"
  Client.ExecuteAsync Request, "CallbackWithArgs", New Array("state", "values")

  ' Execution continues, handle responses when they comes back
End Sub

Sub SimpleCallback(Response As RestResponse)
  ' Handle response
End Sub
Sub CallbackWithArgs(Response As RestResponse, Args As Variant)
  ' Handle response and args
End Sub
```

### GetJSON
`GetJSON(Url {String}, [Options] {Dictionary}) -> {RestResponse}` GET JSON from the given url with options

```VB
Dim Client As New RestClient
Dim Response As RestResponse
Set Response = Client.GetJSON("https://www.website.com/api/...")
' or
Dim Options As New Dictionary
Options.Add "Headers", New Dictionary
Options("Headers").Add "Key", "Value"
' Options include Headers, Cookies, QuerystringParams, UrlSegments
Set Response = Client.GetJSON("https://www.website.com/api/...", Options)
```

### PostJSON
`PostJSON(Url {String}, Body {Dictionary}, [Options] {Dictionary}) -> {RestResponse}` POST JSON Body to the given url with options

```VB
Dim Client As New RestClient
Dim Response As RestResponse
Dim Body As New Dictionary
' ... setup Body
Set Response = Client.PostJSON("https://www.website.com/api/...", Body)
' or
Dim Options As New Dictionary
Options.Add "Headers", New Dictionary
Options("Headers").Add "Key", "Value"
' Options include Headers, Cookies, QuerystringParams, UrlSegments
Set Response = Client.GetJSON("https://www.website.com/api/...", Body, Options)
```

### SetProxy
`SetProxy(ProxyServer {String}, [Username] {String}, [Password] {String}, [BypassList] {Variant}))` Set proxy and proxy credentials to be used with each request

```VB
Client.SetProxy "127.0.0.1:8888"
' or
Client.SetProxy "127.0.0.1:8888", "ProxyUsername", "ProxyPassword"
```

### TimeoutMS

`Integer` Maximum time to wait for request to complete (5 seconds is default)

```VB
Client.TimeoutMS = 10000
```