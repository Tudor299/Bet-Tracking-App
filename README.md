# Bet Tracking - Sport betting statistics

This application provides a way of tracking football bets as well as obatining up-to-date statistics about the top teams in the most competitive European domestic leagues.

## Team Results
Inside the ***get_teams_stats.py*** file, information regarding selected teams are scraped from Transfermarkt and saved inside **xlsx** spreadsheets, both in summary and detail.

The comprehensive list of statistics contains:

- Home matches: wins/draws/losses (+ percentage), points/match, goals scored (+ /match), goals conceded (+ /match) and  goal difference
- Away matches: wins/draws/losses (+ percentage), points/match, goals scored (+ /match), goals conceded (+ /match) and  goal difference
- Total matches: sum of both home and away records

The teams which are tracked are the following, grouped by their respective leagues:

- Premier League
    - Arsenal
    - Chelsea
    - Liverpool
    - Manchester City
    - Manchester United

- La Liga
    - Atletico Madrid
    - Barcelona
    - Real Madrid

- Bundesliga
    - Bayer Leverkusen
    - Bayern Munich
    - Borussia Dortmund
    - Eintracht Frankfurt
    - Mainz
    - Red Bull Leipzig
    - VFB Stuttgart

- Serie A
    - AC Milan
    - Inter Milan
    - Juventus
    - Lazio
    - Napoli
    - AS Roma

- Ligue 1
    - LOSC Lille
    - Olympique Lyon
    - Olympique Marseille
    - AS Monaco
    - OGC Nice
    - Paris Saint-Germain


## Betting Statistics 
The ***extract_bet_info.py*** scirpt uses the Tesseract OCR library to list both the home and away teams and also the date of the match from an uploaded image that is temporarily stored in the current working directory. Then, the result is collected from TheSportsDB using their public API (check out https://www.thesportsdb.com/documentation#v1). The next step is checking the placed bet against the acutal result and updating the betting record and bank balance.

## Application frontend
![frontend](./static/app_frontend.png)
