# Bet Tracking - Sport betting statistics

This application provides a way of tracking football bets as well as obatining up-to-date statistics about the top teams in the most competitive European domestic leagues.

The comprehensive list of teams statistics contains:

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

## Application frontend
![frontend](./static/app_frontend.png)

Under the title, the first three rows give an overview of the current betting record, precisely the win percentage and actual number of successful bets as well as bank balance.

Regarding the buttons, *Add bets* opens an upload window where one can select bets to be processed. Once the files are added, they are copied to the project directory, where they are to be interpreted.  

Next, *Process bets* runs the ***extract_bet_info.py*** script that determines the matches' details and fetches the results from *TheSportsDB*. Additionaly, the second part of the script is responsible for updating the record spreadsheet.  

*Show all bets* shows the current record sheet, that was updated using the previous button. At the end of the document there is another table that shows the success rate for every tracked team, based on the number of bets it appeared in.  

The bottom part of the frontend is responsible for the teams' statistics. Using a drop-down list, the user can select a specific season (starting with 2024/2025).  

*Refresh stats* calls the ***get_teams_stats.py*** script that populates the teams statistics spreadsheets with the relevant information, taking the season as input argument.  

Finally, *Team stats* and *Detailed stats* buttons open the corresponding tables that were generated when refreshing the data.

## Team Results
Inside the ***get_teams_stats.py*** file, information regarding selected teams are scraped from *Transfermarkt* and saved inside **xlsx** spreadsheets, both in summary and detail.

The forementioned teams are grouped by league inside dictionaries. After taking the season as input argument from the frontend, each team has the *Transfermarkt* link with the results from that season set as the value of the pair, with the name as the key. Additionally, all the leagues are also saved inside a key-value pair dictionary.

The following step involves creating spreadsheets for the data, again using the season for the name.

Then, the ***retrieve_data*** function is defined. This is the core part of the script, where the home and away records are scraped, inside the ***section*** variable. This variable contains the entire HTML response body, so a new variable ***table*** is defined to contain only the tables with the number of wins, draws etc. The third value, ***data***, holds the tokenized values, that are then allocated to variables with specific names for each type of metric. The function ends with writing all the information inside the spreadsheet. Note: only the table contents are populated at this step, without column and row heads.

The next part is the actual calling of the function using a for loop based on each league. Here, ***k*** and ***v*** represent the key-value pairs for the leagues, whereas ***i*** is the index allocating the correct cell for the data to be written.

The last portion of the script takes care of the column heads - populated with each metric significance - and row heads - populated with the teams' names - for both the simplified and detailed spreadsheets, differentiated by the ***_detailed*** suffix.

## Betting Statistics
In order to successfully process bets, the uploaded images follow a specific template, like the one below:  

![demo-bet](./static/2026_05_09.jpg)

The picture must contain the next metrics, in this exact order so that they can be tokenized accordingly: home team, away team, bet (can be final result or double chance) and wager. The name of the file must also correspond to the date of the match in yy_mm_dd format.  

Inside the ***extract_bet_info.py*** script, the function ***retrieve_data*** is called, which uses the Tesseract OCR library to make out both the home and away teams and also the date of the match from an uploaded image that is temporarily stored in the current working directory. Again, each league is stored as a dictionary containing all tracked teams. Then, the result is collected from *TheSportsDB* using their public API (check out https://www.thesportsdb.com/documentation#v1) and the league's code based on the key of the dictionary. The next step is checking the placed bet against the acutal result and updating the betting record and bank balance.  

Just like with the teams statistics, the script is responsible as well for creating the ***placed_bets.xlsx*** spreadsheet, where all the results are tracked. The cell showing the success of the bet is marked with either 1 or 0. On the right side of the document one can see a detailed balance record. A second sheet shows how each team performed across all bets.
