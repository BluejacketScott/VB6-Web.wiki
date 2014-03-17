## Example

```VB
Set Response = Client.Execute(Request)

Response.StatusCode ' = 200
Response.StatusDescription ' = "OK"
Response.Content ' = {"a":1,"b":2,"c":3}
Response.Data("a") ' = 1
Response.Data("b") ' = 2
Response.Data("c") ' = 3
```

### StatusCode
`{StatusCodes}` Http status code (200, 404, etc) for response

### StatusDescription
`{String}` Description of status code

### Content
`{String}` Raw response content string

### Data
`{Variant}` Parsed response content (parsed using `Request.Format`)

```VB
' Response.Content = {"a":1,"b":3.14,"c":true,"d":"Howdy","e":[1,2,3]}
' Response.Data -> Dictionary
Response.Data("a") ' = 1
Response.Data("b") ' = 3.14
Response.Data("c") ' = True
Response.Data("d") ' = "Howdy"
Response.Data("e")(2) ' = 2

' Response.Content = ["a","b","c"]
' Response.Data -> Collection
Response.Data(1) ' = "a"
Response.Data(2) ' = "b"
Response.Data(3) ' = "c"
```

### Body
`{Variant}` Raw binary body of response

### Headers
`{Collection}` Collection of headers that were included with response (Format {key: "...", value: "..."})

```VB
Dim Header As Dictionary
For Each Header In Response.Headers
    Debug.Print "Key: " & Header("key") & ", Value: " & Header("value")
Next Header
```

### Cookies
`{Dictionary}` Cookies that were included with response