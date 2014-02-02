## Example

```VB
Dim Client As New RestClient
Client.BaseUrl = "https://www.website.com/api"

Dim Request As New RestRequest
' ... setup Request

Dim Response As RestResponse
Set Response = Client.Execute(Request)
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

### SetProxy
`SetProxy(ProxyServer {String}, [Username] {String}, [Password] {String}, [BypassList] {Variant}))` Set proxy and proxy credentials to be used with each request

```VB
Client.SetProxy "127.0.0.1:8888"
' or
Client.SetProxy "127.0.0.1:8888", "ProxyUsername", "ProxyPassword"
```