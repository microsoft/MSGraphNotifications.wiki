The new and improved, lightweight Microsoft Graph notifications client Software Development Kit, SDK, allows you to update the state of a notification and synchronize that state across all your devices. The client-side SDK will initiate a subscription with the Microsoft Graph notification service, allowing your application to start receiving notifications that are published by your application server and targeted at the currently signed-in user. Subsequently, the client-side SDK helps you manage the notifications on the client side that includes receiving new incoming notifications, managing the state of notifications for scenarios like universal dismiss, and retrieving full notification history.

## CONCEPTS
**Push notifications** are messages that will notify the user about something regardless of the state of the device (locked, unlocked, app closed, etc.). Push notifications are very useful and are a great way to share real time information and updates. Push notifications typically target specific devices. 

**User notifications** are push notifications that are targeted to specific users. User notifications take push notifications a step further by helping to provide more intelligent notifications. Having the ability to target specific users instead of devices, allows users to get notifications across all their subscribed devices. This helps users to stay up to date on updates and information regardless of what device they are currently using. 

**Graph notifications** is Microsoft’s product for user notifications, and it provides the benefits of user notifications as mentioned above. Graph notifications allow application developers to send User notifications to all devices owned by a specific user. To achieve this, the Graph notifications service uses a single REST API request, without needing to manage the devices themselves. For example, when a Graph notification is dismissed by “swiping away” the pop up on the screen, the application client on that device can make a call back to Graph notifications with another Rest API. This allows the service to send a raw notification to the other devices that the user owns, dismissing that notification on their screen as well. This scenario described the universal dismiss feature that makes Graph notifications unique in comparison to other notification services.
 
## HOW TO

You must make end-users sign-in and your code must ping the Graph notifications server to subscribe for notifications. 

### Adding the SDK to your app

`npm install @microsoft/user-notifications-client`

### Signing in Your User

Microsoft Graph notifications, like many other resource types in Microsoft Graph, are centralized around users. In order for your app to subscribe to and start receiving notifications for the signed in user, you first need to obtain a valid OAuth token to be used in the registration process. You can use your preferred method of generating and managing the OAuth tokens. The recommended library is [Msal.js](https://www.npmjs.com/package/msal). We do not currently support simultaneous users, but we do support multiple users.

**How to Handle an OAuth token**

* Call userNotificationApiImp.setOAuthAccessToken() to pass token directly to server
* If OAuth expires, Graph Notification services will fail
* To update token, call Graph Notification service and update token
* Retry is driven by the developer

**We support two types of identity**

* Azure Active Director (AAD) account
* Personal Microsoft account

**The following scopes should be included in the sign-in request (based on the end user's account type)**

* https://activity.windows.com/useractivity.readwrite.createdbyapp for personal Microsoft accounts
* https://activity.microsoft.com/useractivity.readwrite.createdbyapp for Azure Active Directory accounts

## Supported Graph Notifications Service API functions

### Subscribe to User Notifications 
 
To subscribe to User notifications, create a new Graph notifications push notification subscription for a client device (end-user and Graph notifications app identity). The Graph notification service returns the User notification Subscription ID (UNSID) for this subscription and sets this subscription as the current one.
To associate with various devices, users must subscribe to receive user notifications on all their devices. The device tells the server that it exists.

1. Create an instance of UserNotificationApiImpl.
2. Call the method userNotificationApiImpl.subscribeToUserNotificationsAsync(crossDeviceAppDomain, appDisplayNameForMicrosoftAnalytics, webPushSubscription).

**Example using modern JavaScript (with async/await)**

`accessToken = ...; // the access token obtained from "Signing in your user" section`
`// create an instance of UserNotificationApiImpl`
`let userNotificationApiImpl = new UserNotificationApiImpl(token);`
`// create a new Graph Notifications push notification subscription and set it as the current one for this client instance, or update the current subscription if one already exists.`
`let userNotificationSubscriptionResult = await userNotificationApiImpl.subscribeToUs`

### Unsubscribe from User Notifications

To unsubscribe from User notifications, call the client SDK to delete the current subscription. The SDK deletes the current Graph notifications push notification subscription and clears all saved data for the Graph notifications client.
Receiving and Managing User Notifications
Web push notifications can be received only within the context of a service worker. For more details about how web push works please see Web Push Notifications.

**Handling incoming push notification signals**

Once a service worker and web push subscription are created, your application can receive push notifications. As described in Handling push events a push event handler can be created for receiving the push notification (into the service worker).
When a push notification is received the method userNotificationApiImpl.processPushNotificationAsync(notificationPayload: string) can be called, which will try to parse the given push notification payload from the web push service as a Graph Notifications push notification, and do additional processing as needed (see notes).

**Below is sample code which runs inside the service worker.**

It registers an event handler for the web push event which calls the method userNotificationApiImpl.processPushNotificationAsync(notificationPayload) just described. If the push notification came from Graph notifications, the sample code then displays a pop-up notification on the client device.

`self.addEventListener('push', function(event) {`
  `event.waitUntil((async () => {`
    `let payloadText = event.data != null ? event.data.text() : "";`
    `let processedPushNotification = await userNotificationApiImpl.processPushNotificationAsync(payloadText);`
    `if (processedPushNotification.isUserNotificationPush) {`
       `// this push notification came from Graph notifications.`
       `// show a pop-up notification. if status is success and at least one`
       `// Graph notification was present, show it. otherwise show an error message.`
       `const title = 'Notification received';`
       `let body = 'there were some problems. Open the console for more details!';`
       `if (processedPushNotification.status === UserNotificationApiResultStatus.Succeeded &&`
           `processedPushNotifications.userNotifications.length !== 0) {`
         `body = processedPushNotification.userNotifications[0].payload.rawContent || body;`
       `}`
       `let options = { body: body };`
       `await registration.showNotification(title, options);`
    `} else {`
       `// this push notification did NOT come from Graph notifications.`
       `// so do something else with it.`
    `}`
  `})());`
`});`

## Update notification states

If a notification state change is initiated, the application needs to call the SDK to update the notification’s state so that it can be updated/synced across all devices owned by the currently logged in user. 

**There are two types of state changes that developers have control over**

1. **User action state** provides more details on a given state such as dismissed, activated, snoozed.
2. **Read state** checks whether a notification is read or unread.

The Graph notification service determines a status state that communicates if a notification is new, updated or deleted. This helps so that a notification can be sent to the other devices owned by the user that as notification was deleted.

**The following sample code is an example of initiating a request for updating the read state of a notification:**

`let userNotificationApiImpl = ...; // create an instance of the UserNotificationApiImpl`
`let notificationId = ...; // obtain the notification id for which the read state needs to be changed`
`let readState = true; // change the read state to true`
`let userNotificationUpdateResult = await userNotificationApiImpl.updateNotificationReadStateAsync(notificationId, readState);`

### Delete a User Notification

A notification is removed from the user notification store only if it is expired or explicitly deleted. A user notification is not deleted when you update the UserActionState to be Dismissed, because the semantic definition of UserActionState is defined by the application itself.

**The following sample code is an example of initiating a request for deleting a notification**

`let userNotificationApiImpl = ...; // create an instance of the UserNotificationApiImpl`
`let notificationId = ...; // obtain the notification id for which the read state needs to be changed`
`let userNotificationUpdateResult = await userNotificationApiImpl.deleteNotification`

### Send a User Notification

Raw notifications are intended to be read and acted on by background code by app developer.
Users are expected to act on visual notifications.

**Device-specific data and Subscription-specific data**

1.	Device specific data includes the ID of a device. When you explicitly unsubscribe, we clear all data about the device.
2.	Subscription-specific data is cleared when you subscribe or re-subscribe. Subscription specific data includes the following:
* User Notification Subscription ID
* “Timestamp” of notification feed. When you subscribe, we may need to fetch the notification payload and instead of fetching all notification history, we fetch at that timestamp. The timestamp is associated with the last processed push notification.

> Note: Data will not be cleared if your subscription expires and you don’t re-subscribe. Subscription expires in 30 days. When you subscribe, we tell the expiration date of the subscription.
