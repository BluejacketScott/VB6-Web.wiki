Excel-REST is set of convenience classes aimed to dramatically simplify interacting with REST Webservices from Excel. It consists of three primary parts:

### Components
- [RestRequest](https://github.com/timhall/Excel-REST/wiki/RestRequest)

    Create a rich definition of the request, including Resource (URL), Method (GET, POST, etc), Format (json), Headers, Querystring, Body, and more. [Read More](https://github.com/timhall/Excel-REST/wiki/RestRequest)

- [RestClient](https://github.com/timhall/Excel-REST/wiki/RestClient)

    Execute RestRequests, both sync and async. [Read More](https://github.com/timhall/Excel-REST/wiki/RestClient)

- [RestResponse](https://github.com/timhall/Excel-REST/wiki/RestResponse)

    Response from RestRequest, including StatusCode (Ok, Created, etc), Content, and response content parsed     using the request format. [Read More](https://github.com/timhall/Excel-REST/wiki/RestResponse)

### Examples:

- Google Maps
- Twitter
- [Salesforce](https://github.com/timhall/Excel-REST/wiki/Salesforce)
- [Google APIs](https://github.com/timhall/Excel-REST/wiki/Google-APIs)

See the examples/ folder to see these examples in action

### Additional topics:

- [Authentication](https://github.com/timhall/Excel-REST/wiki/Authentication)
- [Implementing your own IAuthenticator](https://github.com/timhall/Excel-REST/wiki/Implementing-your-own-IAuthenticator)