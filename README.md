# Source data

`01 Call-Center-Dataset.xlsx` comes from PwC Switzerland's Power BI job simulation on
[Forage](https://www.theforage.com/), Task 1 "Call Centre Trends": 5,000 calls to the
fictional telecom PhoneNow between 1 January and 31 March 2021, in 10 columns:

| Column | Example | Notes |
|---|---|---|
| Call Id | ID0001 | |
| Agent | Diane | 8 agents |
| Date | 2021-01-01 | stored as text |
| Time | 09:12:58 | arrival time |
| Topic | Contract related | 5 topics, treated as skills |
| Answered (Y/N) | Y | N = abandoned |
| Resolved | Y | |
| Speed of answer in seconds | 109 | blank when unanswered |
| AvgTalkDuration | 0:02:23 | the call's talk time; blank when unanswered |
| Satisfaction rating | 3 | 1 to 5; blank when unanswered |

The file is kept unmodified (SHA-256 `69147b874c87409ebc4b2a8e08aae13a1a2dd60c95dd69cec4339e529c8716bc`)
so every number in this repository can be reproduced. The data belongs to PwC and is not
covered by this repository's licence; you can also download it yourself from the simulation.
