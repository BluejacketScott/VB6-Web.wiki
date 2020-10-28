An example of using Salesforce with VB6-Web is included in the examples/ folder of this project. Some details:

## Authentication

1. Use the instructions in [Setup Salesforce](https://github.com/BluejacketSoftware/VB6-Web/blob/master/examples/salesforce/Setup%20Salesforce.md) to get a consumer key and secret
2. Using the [Username-Password OAuth Authentication Flow](http://www.salesforce.com/us/developer/docs/api_rest/Content/intro_understanding_username_password_oauth_flow.htm), use the OAuth2Authenticator and set it up as follows:

````vb
Dim Auth As New OAuth2Authenticator
Auth.Setup _
    ClientId:="ConsumerKey", _
    ClientSecret:="ConsumerSecret", _
    Username:="Username", _
    Password:="Password" & "SecurityToken"

Auth.SetupTokenUrl "https://login.salesforce.com/services/oauth2/token?grant_type=password"
Set Client.Authenticator = Auth
````

## Generic Object Request

Requests for objects (Accounts, Contacts, etc) pass through a general "sobjects" resource and therefore a generic object request can be created.

````vb
Public Function ObjectRequest(ObjectName As String, ObjectId As String) As RestRequest
    Dim Request As New WebRequest
    Request.Resource = "services/data/{ApiVersion}/sobjects/{ObjectName}/{ObjectId}"
    Request.AddUrlSegment "ApiVersion", "v26.0"
    Request.AddUrlSegment "ObjectName", ObjectName
    Request.AddUrlSegment "ObjectId", ObjectId
    Set ObjectRequest = Request
End Function

' e.g. Client.Execute(ObjectRequest("Account", "Id...12345"))
````

The example includes details on using async methods, updating objects, and setting up an simple implementation.