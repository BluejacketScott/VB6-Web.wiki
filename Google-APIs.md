(In Progress)

An example of using Google APIs with Excel-REST is included in the `examples/` folder of the project. Some details:

## Authentication

There are many approaches to using Google's OAuth 2.0 authentication, but for use with Excel-REST, none that require a callback url could be used. That limits the authentication approach to [Installed Application / Device](https://developers.google.com/accounts/docs/OAuth2#installed).

1. Go to [Google's API Console](https://code.google.com/apis/console#access) to create a new application with Google. In the Client ID Settings section, select Installed application and Other. Store the generated Client Id and Secret.
2. Add the `GoogleAuthenticator` class to your Excel project and set it up as follows:



### Links:
- [Using OAuth 2.0 to Access Google APIs, Installed Application / Devices](https://developers.google.com/accounts/docs/OAuth2#installed)
