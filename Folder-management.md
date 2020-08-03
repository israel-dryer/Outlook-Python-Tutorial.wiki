It's important to know how to navigate folders in Outlook. This will prove very useful when you want to perform mail searches, organize your mail into different folders, or send mail that you have saved in the drafts folder. 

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

## Navigating folders

There are two primary ways to access folders in Outlook... the first is with the `GetDefaultFolder` method, and the second is with indexing.

**GetDefaultFolder**.  This method accepts as an argument any one of a list of [enumerations](https://docs.microsoft.com/en-us/office/vba/api/outlook.oldefaultfolders) or codes that stand for a default folder type. For example the default folder type for **drafts** is `16`, the **inbox** is `6`, etc...

```python
# get the default drafts folder
drafts = namespace.GetDefaultFolder(16)
inbox = namespace.GetDefaultFolder(6)
```

Another way of accessing the drafts folder is to explicitly index it. You can index the folder in several ways... so whichever way you find more convenient or useful at the time is the one you should use. In this example, let's say that I have a a folder called "python-mail" in my inbox, and it happens to be the first of many folders in my inbox. Here are a few ways in which I can access that folder object: 
```python
# by name
pyfolder = inbox.Folders['python-mail']

# by index starting at zero
pyfolder = inbox.Folders[0]

# by index starting at one
pyfolder = inbox.Folders.Item(1)
```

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