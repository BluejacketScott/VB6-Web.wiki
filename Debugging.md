Debugging Excel-REST can be difficult due to the complexity of the library, but I have found the following tips helpful for setting breakpoints to get an idea of what's occurring under the surface:

(Note: line numbers may change as the library changes)

### General

1. Execute: `RestHelpers.ExecuteRequest:465`
1. ExecuteAsync: `RestHelpers.ExecuteRequestAsync:497`
1. Callback: `RestRequest.ReadyStateChangeHandler:370`
1. Timeout, sync: `RestHelpers.ExecuteRequest:472`
1. Timeout, async: `RestHelpers.TimeoutTimerExpired:657` + `RestRequest.TimedOut:408`

### Request

1. Request.Url, without Authenticator: `RestClient.HttpSetup:132` + `RestRequest.FormattedResource:104`
1. Request.Body, sync: `RestHelpers.ExecuteRequest:465` + `RestRequest.Body:141`
1. Request.Body, async: `RestHelpers.ExecuteRequestAsync:465` + `RestRequest.Body:141`
1. Request.Headers: `RestHelpers.SetHeaders:422`
1. Request.Cookies: `RestHelpers.SetHeaders:427`
1. Request.Proxy: `RestHelpers.PrepareProxyForHttpRequest:440`

### Response

1. Response.Data: `RestHelpers.CreateResponseFromHttp:530`
1. Response.Headers: `RestHelpers.ExtractHeadersFromResponseHeaders:603`
1. Response.Cookies: `RestHelpers.ExtractCookiesFromHeaders:570`

### Tips

1. Determining what's stored in Headers, Parameters, Segments, Cookies, Body, and other dictionaries: Set breakpoint at issue, open Immediate Window (Ctrl + g), and use the following: `? RestHelpers.ConvertToJSON(...Dictionary...)` (`?` is short for `Debug.Print`). For example to view the `Headers` saved for `YourRequest`, use: `? RestHelpers.ConvertToJSON(YourRequest.Headers)`