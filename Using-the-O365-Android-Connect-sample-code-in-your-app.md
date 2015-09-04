The goal of the Office 365 Connect sample for Android is to help you get your app connected to Office 365 data and services. In as little time as possible.

The main steps that you have to take to get your app connected are: 

## Copy gradle dependencies ##

Copy the following line to the [build.gradle](https://github.com/OfficeDev/O365-Android-Connect/blob/master/app/build.gradle) file of your app module.
```java
// Azure Active Directory Library
compile 'com.microsoft.aad:adal:1.1.7'
```
## Request permissions in the app manifest ##

Your app requires the following permission to call into Office 365 services. Copy these lines to the [app manifest](https://github.com/OfficeDev/O365-Android-Connect/blob/master/app/src/main/AndroidManifest.xml) in your app module.

```xml
<!-- Required to connect to Office 365 -->
<uses-permission android:name="android.permission.INTERNET" />
```
## Create a Constants interface ##

The Connect sample relies on a Java interface to store and retrieve information required to connect to Office 365. Create a [Constants.java](https://github.com/OfficeDev/O365-Android-Connect/blob/master/app/src/main/java/com/microsoft/office365/connect/Constants.java) file with the following code:

```java
static final String AUTHORITY_URL = "https://login.microsoftonline.com/common";
// Update these two constants with the values for your application:
static final String CLIENT_ID = "<Your client id here>";
static final String REDIRECT_URI = "<Your redirect URI here>";
static final String UNIFIED_API_ENDPOINT = "https://graph.microsoft.com/beta/";
static final String UNIFIED_ENDPOINT_RESOURCE_ID = "https://graph.microsoft.com/";
```
Make sure to update the CLIENT_ID and REDIRECT_URI variables with the values from your Azure app registration.

## Copy the AuthenticationManager class to your project ##

Copy the [AuthenticationManager](https://github.com/OfficeDev/O365-Android-Unified-API-Connect/blob/master/app/src/main/java/com/microsoft/office365/connect/AuthenticationManager.java) class to your project. Make sure to update the namespace in the class to match your app module namespace.

Now you can use some code similar to the [ConnectActivity](https://github.com/OfficeDev/O365-Android-Unified-API-Connect/blob/master/app/src/main/java/com/microsoft/office365/connect/ConnectActivity.java) class whenever you want to connect to Office 365.
```java
   final Intent sendMailIntent = new Intent(this, SendMailActivity.class);
   AuthenticationManager.getInstance().setContextActivity(this);
   AuthenticationManager.getInstance().connect(
      new AuthenticationCallback<AuthenticationResult>() {
      /**
      * If the connection is successful, the activity extracts the username and
      * displayableId values from the authentication result object and sends them
      * to the SendDraftMail activity.
      * @param result The authentication result object that contains information about
      *               the user and the tokens.
      */
      @Override
      public void onSuccess(AuthenticationResult result) {
         Log.i(TAG, "onConnectButtonClick - Successfully connected to Office 365");
         sendMailIntent.putExtra("givenName", result
            .getUserInfo()
            .getGivenName());
         sendMailIntent.putExtra("displayableId", result
           .getUserInfo()
           .getDisplayableId());
        startActivity(sendMailIntent);
        resetUIForConnect();
     }
     @Override
     public void onError(final Exception e) {
        Log.e(TAG, "onCreate - " + e.getMessage());
        if (!(e instanceof AuthenticationCancelError)) {
           showConnectErrorUI();
        } else {
           resetUIForConnect();
        }
     }
  });
```

## Implement the `onActivityResult` method ##

In the activity where you want to connect to Office 365, implement the onActivityResult method. Here is some example code:

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        Log.i(TAG, "onActivityResult - AuthenticationActivity has come back with results");
        super.onActivityResult(requestCode, resultCode, data);
        AuthenticationManager
                .getInstance()
                .getAuthenticationContext()
                .onActivityResult(requestCode, resultCode, data);
    }

## Get the discovery info for the service that you want to access ##

Copy the [DiscoveryController](https://github.com/OfficeDev/O365-Android-Connect/blob/master/app/src/main/java/com/microsoft/office365/connect/DiscoveryController.java "DiscoveryController") class to your app module. Make sure to update the namespace to that of your module.

This class provides a helper method to obtain the Office 365 service information that you can use to create a client object. Here is some example code from the [SendMailActivity](https://github.com/OfficeDev/O365-Android-Connect/blob/master/app/src/main/java/com/microsoft/office365/connect/SendMailActivity.java) class.

    final SettableFuture<ServiceInfo> serviceDiscovered;

    serviceDiscovered = DiscoveryController
            .getInstance()
            .getServiceInfo(Constants.MAIL_CAPABILITY);

    Futures.addCallback(serviceDiscovered,
            new FutureCallback<ServiceInfo>() {
                @Override
                public void onSuccess(ServiceInfo serviceInfo) {
                    Log.i(TAG, "onSendMailButtonClick - Mail service discovered");

                @Override
                public void onFailure(final Throwable t) {
                    Log.e(TAG, "onSendMailButtonClick - " + t.getMessage());
                }
            });


## Get and use a client object ##

Finally, you can create a client object. You can find the code that creates and uses the client object in the [MailController](https://github.com/OfficeDev/O365-Android-Connect/blob/master/app/src/main/java/com/microsoft/office365/connect/MailController.java) class.

Here is the code that creates the client object:

    AuthenticationManager.getInstance().setResourceId(mServiceResourceId);
    ADALDependencyResolver dependencyResolver = (ADALDependencyResolver) AuthenticationManager
            .getInstance()
            .getDependencyResolver();

	// You obtain the mServiceEndpointUri from the previous step, 
	// get the discovery info for the service that you want to access.
    OutlookClient mailClient = new OutlookClient(mServiceEndpointUri, dependencyResolver);

And here is how you can use the client object:

    // Contact the Office 365 service and try to deliver the message.
    ListenableFuture<Integer> mailSent = mailClient
            .getMe()
            .getOperations()
            .sendMail(messageToSend, true);
    Futures.addCallback(mailSent,
            new FutureCallback<Integer>() {
                @Override
                public void onSuccess(Integer mailItemId) {
                    Log.i(TAG, "sendMail - Email sent");
                    result.set(true);
                }

                @Override
                public void onFailure(Throwable t) {
                    Log.e(TAG, "sendMail - " + t.getMessage());
                    result.setException(t);
                }
            });