So, you want to send bulk mail from Outlook? Technically, you cannot send bulk mail from Outlook because of the [sending limits](), but there are some methods that you can use to work around them.  The most challenging limit is the 30 emails per minute limit. From my experience, you can send more than 30 per minute through your Outbox, but they will not be delivered to the recipient at a rate faster than 30 per minute. Also, you want to avoid pushing thousands of emails to your Outbox at once because it can cause Outlook to become unresponsive and crash... potentially eating away all your time savings by having to restart. I've been able to successfully push about 100 emails per minute and keep everything running smoothly. However, for this example, I'm going to push the emails through the Outbox at a rate of 30 per minute, which is the same rate at which they will be delivered.

## Method 1 - Create and send (single-step)

With this method, the emails are created and then sent at a rate of 30 per minute by using a timer. It's very simple to implement and easy to understand. I have a list of fake emails that I'm going to use as an example which contains a name and email address for approximately 48 individuals.

```python
import csv
from time import sleep
import win32com.client as client

# extract the distribution list
with open('birthday_people.csv', newline='') as f:
    reader = csv.reader(f)
    distro = [row for row in reader]

html_template = """
    <div>
        <h1 style="font-family: 'Lucida Handwriting'; font-size: 56; font-weight: bold; color: #9eac9c;"> Happy Birthday!! </h1>
        <span style="font-family: 'Lucida Sans'; font-size: 28; color: #8d395c;"> {}, wishing you all the best on your birthday!! </span>
    </div><br>
    <div>
        <img src="https://hips.hearstapps.com/hmg-prod.s3.amazonaws.com/images/cute-birthday-instagram-captions-1584723902.jpg" width=50%>
    </div>
    """

# create outlook objects
outlook = client.Dispatch('Outlook.Application')

for i, (name, email) in enumerate(distro):
    # send emails in batches of 30 per minute
    if (i+1) % 30 != 0:
        # create the message
        message = outlook.CreateItem(0)

        # set message parameters
        message.To = email
        message.Subject = 'Happy Birthday!!'
        message.HTMLBody = html_template.format(name)

        # send the message
        message.Send()
    else:
        # wait for 1 minute before sending another batch of emails
        sleep(60)
```

Some of the skills that you've learned already are used in this example, such as [email templates](https://github.com/israel-dryer/Outlook-Python-Tutorial/wiki/Email-templates) and [html formatted emails](https://github.com/israel-dryer/Outlook-Python-Tutorial/wiki/HTML-formatted-email).

## Method 2 - Create all, then send (Two Steps)  

With this method, all of the emails are created first and then saved in the drafts folder. Then, I search the drafts folder for the emails that I want to send at a rate of 30 per minute by using a timer. This one is a little more complicated, but can be useful if you want to separate the creation and sending stages. Everything else about the email is exactly the same.

```python
import csv
from time import sleep
import win32com.client as client

# extract the distribution list
with open('birthday_people.csv', newline='') as f:
    reader = csv.reader(f)
    distro = [row for row in reader]

html_template = """
    <div>
        <h1 style="font-family: 'Lucida Handwriting'; font-size: 56; font-weight: bold; color: #9eac9c;"> Happy Birthday!! </h1>
        <span style="font-family: 'Lucida Sans'; font-size: 28; color: #8d395c;"> {}, wishing you all the best on your birthday!! </span>
    </div><br>
    <div>
        <img src="https://hips.hearstapps.com/hmg-prod.s3.amazonaws.com/images/cute-birthday-instagram-captions-1584723902.jpg" width=50%>
    </div>
    """

# create outlook objects
outlook = client.Dispatch('Outlook.Application')

# create all email messages
for i, (name, email) in enumerate(distro):
    # create the message
    message = outlook.CreateItem(0)  

    # set message parameters
    message.To = email
    message.Subject = 'Happy Birthday!!'
    message.HTMLBody = html_template.format(name)

    # save the message
    message.Save()
   
# extract all relevant messages from the drafts folder
namespace = outlook.GetNamespace("MAPI")
drafts_folder = namespace.GetDefaultFolder(16)
messages = [item for item in drafts_folder.Items if item.Subject.startswith('Happy Birthday')]

# send messages in batches of 30
for i, message in enumerate(messages):
    if (i+1) % 30 != 0:
        message.Send()
    else:
        # wait for 1 minute before sending another batch of emails
        sleep(60)
```

This method requires you to [iterate through the drafts folder](https://github.com/israel-dryer/Outlook-Python-Tutorial/wiki/Navigating-folders). However, pretty much everything else is familiar from the previous example.