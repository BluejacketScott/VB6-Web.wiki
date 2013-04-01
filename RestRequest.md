### Resource {String}
All that's required to create a request is the desired resource. Everything else uses defaults (GET + json)

```VB
Dim Request As New RestRequest
Request.Resource = "resource/url"
```

The Resource will be appended to the BaseUrl set in the RestClient

Example:
```VB
Dim Client As New RestClient
Client.BaseUrl = "https://api.example.com/"
Dim Request As New RestRequest
Request.Resource = "resource/url"

' Requested resource: https://api.example.com/resource/url
```

More detail will be coming later, in the meantime, here is an example using all of the RestRequest methods / properties

```VB
Dim Request As New RestRequest
Request.Resource = "resource/{keyword}/{format}"

Request.
```