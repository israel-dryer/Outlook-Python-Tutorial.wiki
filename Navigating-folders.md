If you plan on saving your emails and then sending them later, you will need to access the drafts folder. And, unless you want to send every email in your drafts folder (sometimes not a desired action) you will also need to search for the relevant drafts (I typically do this by checking the `Subject` line text).

## The namespace object

In order to access folders in Outlook you'll need to use the `Namespace` object, [which provides methods and properties that are designed for this](https://docs.microsoft.com/en-us/office/vba/api/outlook.namespace). There are many other things that you can do with the `Namespace` object, but I'll explore those in more detail in future tutorials.

Create the Outlook instance as before to get started; then use the `GetNamespace` method of the outlook instance to get the `Namespace` object. You'll pass "MAPI" as the argument, which is the only argument that the `GetNamespace` method accepts for the Outlook instance.

```python
import win32com.client as client

# create outlook instance
outlook = client.Dispatch('Outlook.Application')

# get the namespace object
namespace = outlook.GetNamespace("MAPI")
```

## Getting the drafts folder

The easiest way to access the **Drafts** folder is to get the default folder of the account that is currently logged on. You can see a [list of enumerations](https://docs.microsoft.com/en-us/office/vba/api/outlook.oldefaultfolders) that show you what codes to use for various folders. In this case, the default folder code for **Drafts** is _16_.

```python
# get the default drafts folder
drafts = namespace.GetDefaultFolder(16)
```

Another way of accessing the drafts folder is to explicitly index it by name... For example, if my default profile was "izzy_analytics@outlook.com", then I could access the drafts folder like so:

```python
# get the drafts folder by indexing
account_folder = namespace.Folders['izzy_analytics@outlook.com']
drafts = account_folder.Folders['drafts']

# the two steps above can be combined into one
drafts = namespace.Folders['izzy_analytics@outlook.com'].Folders['drafts']
```

## Folders, Folder, and Items

You'll notice that the `Namespace` object has a `Folders` property, which [represents a collection of all the folders contained](https://docs.microsoft.com/en-us/office/vba/api/outlook.namespace.folders) in the `Namespace`. Each folder has both a `Folders` property and a `Folder` property. The `Folder` property has [methods and properties associated with it as well](https://docs.microsoft.com/en-us/office/vba/api/outlook.folder), including `Items`, which is a [collection of all the Outlook items in that folder](https://docs.microsoft.com/en-us/office/vba/api/outlook.folder.items). By iterating through the `Items` property in the "Drafts" folder, you can access the `MailItem` for each email that will allow you to validate and send any draft that you wish to send.

## Iterating through mail items

In the example below, I'm iterating through the drafts folder, checking for a particular subject keyword, and then sending the email.

```python
# iterate through each item
for item in drafts.Items:
    # check if subject line (string) starts with "Happy Birthday"
    if item.Subject.startswith('Happy Birthday'):
        item.Send()
```

Generally, it is _NOT_ a good idea to change an object which you are iterating over...(which is what happens if you delete or send the item from the `Items` property). A better way to handle the code above is by creating a _list of relevant emails_, and then sending from that "filtered" list. If the `Items` object changes while you are iterating over it, you will end up with items that do not get sent.

```python
# filter drafts to include only birthday emails
relevant_items = [item for item in drafts.Items if item.Subject.startswith('Happy Birthday')]

# send each item in the filtered list
while relevant_items:
    mail = relevant_items.pop()
    mail.Send()