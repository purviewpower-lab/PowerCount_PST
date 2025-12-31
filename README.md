# PowerCount_PST
A Powershell script that -
- Opens each PST in a folder utilising Outlook’s COM interface.
- Checks the file and any folders for content, disregarding any empty folders
- Returns the count and dismounts the .PST
- Summarises the outputs in a nice neat table for you.

Example execution -

<img width="707" height="133" alt="PSTExample" src="https://github.com/user-attachments/assets/46146275-48a7-46b7-8d47-6b8db9413e73" />

Filepaths with no content are disregarded. I’ve found this a really handy timesaver in scenarios where validation of PST's is required at scale, and hope it’s of some use to the community.
