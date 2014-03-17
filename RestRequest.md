## Example

```VB
Dim Request As New RestRequest

Request.Resource = "records/{record_id}"
Request.Method = httpPOST
Request.Format = json

Request.AddUrlSegment "record_id", 4
Request.AddParameter "last_updated", Now
Request.AddQuerystringParam "key", "API Key"

Request.AddHeader "Authorization", "Bearer (Token)"
Request.AddCookie "Cookie", "Value"

Dim Record As New Dictionary
Record.Add "name", "Bob"
Request.AddBody Record
```

### Resource
`String` Set url of resource (appended to the BaseUrl from the client)

```VB
Request.Resource = "resource/url"
```

### Method
`AvailableMethods` Set method for request (GET, POST, PUT, DELETE, PATCH)

```VB
Request.Method = httpGET
```

### Format
`AvailableFormats` Formats request and response and sets content-type (json or url-encoded)

```VB
Request.Format = json
Request.Format = urlencoded
```

### ContentType
`String` Set content-type for request (set automatically by format, but can be overridden here)

```VB
Request.ContentType = "text/plain"
```

### RequireHTTPS
`Boolean` Use https if protocol (http/https) is not set on BaseUrl

### AddParameter

`AddParameter(Key {String}, Value {Variant})` Add parameters (Added as querystring for GET and body for other request methods)

```VB
Request.AddParameter "origin", "Richmond, VA"
```

### AddQuerystringParam
`AddQuerystringParam(Key {String}, Value {Variant})` Add querystring parameters

```VB
Request.AddQuerystringParam "sensor", "false"
```

### AddUrlSegment
`AddUrlSegment(Segment {String}, Value {String})` Replace `{segments}` in resource

```VB
Request.Resource = "users/{user_id}"
Request.AddUrlSegment "user_id", 4
' -> users/4
```

### AddHeader
`AddHeader(Key {String}, Value {String})` Add key/value to request header

```VB
Request.AddHeader "Authorization", "Bearer (Token)"
```

### AddCookie
`AddCookie(Key {String}, Value {Variant})` Add key/value to request cookies

```VB
Request.AddCookie "Cookie", "Value"
```

### AddBody
`AddBody(bodyVal {Object})` Add body object to be converted based on the set format and submitted with the request

```VB
Dim Record As New Dictionary
Record.Add "name", "Bob"

Request.Format = json
Request.AddBody Record
' -> Converted to JSON on submission: {"name":"Bob"}

' Parameters for non-GET requests are added to body
Request.Method = httpPOST
Request.AddParameter "color", "Blue"

' -> Converted to {"name":"Bob","color":"Blue"}
```

### AddBodyString
`AddBodyString(bodyVal {String})` Add pre-converted string for request body

```VB
Request.AddBodyString "Request submission"
```