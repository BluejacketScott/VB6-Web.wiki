VBA-Web v4.* includes some great new features (Mac support, general VBA compatibility, and lots of updates and bugfixes)

Here's how to transition from v3.* based project to v4.*

## 1. Compile VBAProject

In later steps, the VBAProject will be compiled in an attempt to find items that need to changed. To make it easier to isolate only issues related to upgrading, compile your project before upgrading with `Debug > Compile VBAProject`

## 2. Remove Excel-REST

Remove `RestHelpers`, `RestClient`, `RestRequest`, `RestResponse`, and `IAuthenticator` from your project. 

1. Open Visual Basic editor (`Alt+F11` or `Developer > Visual Basic`)
2. Right-click each Module/Class to remove
3. Click Remove (Filename)

## 3. Install VBA-Web

Open `VBA-Web - Installer.xlsm` to install VBA-Web automatically in your workbook.

1. Browse for the workbook that you want to update
2. Select the components that you want to install
    
    - Install / Update VBA-Web installs the VBA-Web source
    - `AsyncWrapper` is used for providing Async functionality (`ExecuteAsync`) in Windows-only workbooks
    - Select any authenticators that you want to install

3. Click Install / Update

## 4. Remove references to Excel-REST Modules/Classes

1. Use VBA's find-and-replace (Ctrl+h or Edit > Replace) to replace the following:

    - `RestHelpers -> WebHelpers`
    - `RestClient -> WebClient`
    - `RestRequest -> WebRequest`
    - `RestResponse -> WebResponse`
    - `IAuthenticator -> IWebAuthenticator`

## 5. Update async functionality

Currently, async functionality is Windows-only and has been been moved out of the core VBA-Web source. Follow these steps to update any async code you may have:

1. Add `AsyncWrapper` to your project
2. Add an explicit reference to WinHTTP

    `Tools > References` and select `Microsoft WinHTTP Services, version 5.1`

3. Find each instance of `ExecuteAsync` in your project and replace with the following:

    ```VB.net
    TODO
    ```

More information coming soon.