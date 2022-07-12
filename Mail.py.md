Mail.py is a class for handling Outlook emails (.msg files). I originally made this class to parse a group of emails that contained either passwords (to open Excel files) or file hashes (to validate Excel files). In order to differentiate between the two types, I gave the class a variable for _category_. Each mail object stores the content in the variable _content_, which happens when the ```LoadContentFromMail()``` method is called.

# Dependencies
* Typing - used for the ```Any``` type
* [extract_msg](https://pypi.org/project/extract-msg/) - used to load an .msg file object into the class
* [colorama](https://pypi.org/project/colorama/) - used to provide colour to console output

# Variables
* name - The filename of the .msg file
* s_name - A "short" name - something more easily readable. Set with **kwargs
* category - Category of mail, used to differentiate when loading content, but can be none. Set with **kwargs
* path - Path to the .msg file
* ext - File extension - defaults to .msg
* content - A variable to store important/something that needs to be easily accessible in the future
* msg - The ```extract_msg``` instance. Loaded from the ```LoadInstance()``` method. Can access/call extract_msg variables and functions.

# Methods
* ```SetPath()``` - Sets and updates the path to the .msg file, as well as the name (optional)
* ```LoadInstance()``` - Called from ```SetPath()```, loads an instance of ```extract_msg``` into the class using the provided name and file path
* ```LoadContentFroMail()``` - Called by an object to load an important part of the mail into an easily accessible variable

# Usage
```python3
my_mail = Mail(filename="MyMailName-2022-07-12", short_name="My Mail", category="test")
my_mail.SetPath(os.getcwd())
body_lines = my_mail.msg.body.splitlines()


```