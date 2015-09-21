An example of using TODOist API with VBA-Web is included in the `examples/` folder of the project. Some details:

## Authentication

TODOist API is described at [API Documentation | TODOist Developer](https://developer.todoist.com/). Specifically, the Authorization workflow is described at [Authorization OAuth](https://developer.todoist.com/#oauth).

Basically, you need to setup an application in the [Todoist App Management Console](https://developer.todoist.com/appconsole.html), where you will get a *Client ID*, *Client Secret*, and be able to add a *Redirect URL*. Since you probably don't have a redirect server available (or else you wouldn't be using VBA for Web requests...), you should use a fictitious one. You can use something like `https://com.yourappname.redirecturl`. But remember what you set here, because you will need it later.

Now, add the `TODOistAuthenticator` to your project, and set it as follows:

````vb.net
    Dim Auth As New TodoistAuthenticator
    Auth.Setup _
        ClientID:="ClientID", _
        CLIENT_SECRET:="ClientSecret", _
        REDIRECT_URL:="RedirectURL"
    Auth.Scope = "data:read_write"

    Set Client.Authenticator = Auth
````

## Example Request

With authentication setup for your client, you can use the normal request configuration. Here's an example of the desired url for retrieving the list of projects you have and how to setup the request:

````vb.net
' Desired request: POST https://todoist.com/API/v6/sync
'                       ?token="YOUR_RECEIVED_TOKEN"
'                       &seq_no=0
'                       &seq_no_global=0
'                       &resource_types=["projects"]
' Client.BaseUrl = "https://todoist.com/API/v6"

Sub login_example()

    'set TRUE to enable debugging in the immediate window
    WebHelpers.EnableLogging = True

    'as explained before
    Dim Auth As New TodoistAuthenticator
    Auth.Setup _
        ClientID:="ClientID", _
        CLIENT_SECRET:="ClientSecret", _
        REDIRECT_URL:="RedirectURL"
    Auth.Scope = "data:read_write"

    Dim Client As New WebClient
    Set Client.Authenticator = Auth
    Client.BaseUrl = "https://todoist.com/API/v6/"

    'this is common to all requests to TODOist
    Dim Request As New WebRequest
    Request.Method = WebMethod.HttpPost
    Request.Format = WebFormat.FormUrlEncoded
    Request.Resource = "sync"
    Request.AddQuerystringParam "seq_no", 0 'or the last one you received
    Request.AddQuerystringParam "seq_no_global", 0 'or the last one you received

    'this is the specific to the type of request you want
    Request.AddQuerystringParam "resource_types", "[""projects""]"

    'execute
    Dim Response As WebResponse
    Set Response = Client.Execute(Request)

    'do whatever you want with the Response

End Sub
```` 

### Links:
- [TODOist API Documentation](https://developer.todoist.com/)
- [TODOist OAuth2 authentication procedures](https://developer.todoist.com/#oauth)
- [TODOist App Management Console](https://developer.todoist.com/appconsole.html)