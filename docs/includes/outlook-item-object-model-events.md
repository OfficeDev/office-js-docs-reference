| Event | Description | Minimum requirement set |
| --- | --- | :---: |
| `AppointmentTimeChanged` | Occurs when any date or time of the selected appointment or series is changed in Outlook. Only available with task pane implementation. | [1.7](/javascript/api/requirement-sets/outlook/outlook-requirement-set-1-7) |
| `AttachmentsChanged` | Occurs when an attachment is added to or removed from an item. Only available with task pane implementation. | [1.8](/javascript/api/requirement-sets/outlook/outlook-requirement-set-1-8) |
| `EnhancedLocationsChanged` | Occurs when the appointment location is changed in Outlook. Only available with task pane implementation. | [1.8](/javascript/api/requirement-sets/outlook/outlook-requirement-set-1-8) |
| `InfobarClicked` | Occurs in Outlook when an action is selected on a notification message with a defined
custom action.
Currently, **Dismiss** is the only supported action that fires this event.

To add an event handler for the `InfobarClicked` event, use the `addHandlerAsync` method of the `Item` object.
The event handler receives an argument of type
Office.InfobarClickedEventArgs.

**Important**:

- This event can only be handled in a task pane. Function commands can't register a handler for this event.

- Although Outlook on Mac supports the `InsightMessage` notification type, it currently doesn't support the `InfobarClicked` event.
To determine when the **Dismiss** action is selected from the notification, implement a handler for the `OnInfoBarDismissClicked` event instead.
For more information, see Activate add-ins with events.

[Api set: Mailbox 1.10] Only available with task pane implementation. | [1.10](/javascript/api/requirement-sets/outlook/outlook-requirement-set-1-10) |
| `InitializationContextChanged` | Occurs in Outlook when an add-in's task pane is opened from an actionable message,
InsightMessage notification,
Smart Alerts dialog, or
integrated spam-reporting dialog.
This event prevents an add-in from relaunching if its task pane is already open in Outlook.

**Important**: The `InitializationContextChanged` event can only be handled in a task pane. Function commands can't register a handler for this event.

To add an event handler for the `InitializationContextChanged` event, use the `addHandlerAsync` method of the `Item` object.
The event handler receives an argument of type
Office.InitializationContextChangedEventArgs.

[Api set: Mailbox 1.15] Only available with task pane implementation. | [1.15](/javascript/api/requirement-sets/outlook/outlook-requirement-set-1-15) |
| `RecipientsChanged` | Occurs when the recipient list of the selected item or the appointment location is changed in Outlook. Only available with task pane implementation. | [1.7](/javascript/api/requirement-sets/outlook/outlook-requirement-set-1-7) |
| `RecurrenceChanged` | Occurs when the recurrence pattern of the selected series is changed in Outlook. Only available with task pane implementation. | [1.7](/javascript/api/requirement-sets/outlook/outlook-requirement-set-1-7) |
| `SensitivityLabelChanged` | Occurs in Outlook when the sensitivity label of a message or appointment changes. Only available with task pane implementation. | [1.13](/javascript/api/requirement-sets/outlook/outlook-requirement-set-1-13) |
| `SpamReporting` | Occurs in Outlook when an unsolicited message is reported. | [1.14](/javascript/api/requirement-sets/outlook/outlook-requirement-set-1-14) |
