import os
from docx import Document
from docx.shared import RGBColor, Pt
from datetime import datetime
from colorama import init, Fore, Style
from tabulate import tabulate

init(autoreset=True)

# ---------------- Configuration ----------------
MAX_OVERS_PER_BOWLER = 4
DEFAULT_TOTAL_OVERS = 20
DEFAULT_PLAYERS_PER_TEAM = 11

def clear_console():
    os.system('cls' if os.name == 'nt' else 'clear')

# ---------------- Match Setup ----------------
match_name = input("Enter Match Name: ")
filename_base = match_name.replace(" ", "_")
total_overs = int(input(f"Enter total overs for the match (default {DEFAULT_TOTAL_OVERS}): ") or DEFAULT_TOTAL_OVERS)

num_players_a = int(input(f"Number of players in Team A (default {DEFAULT_PLAYERS_PER_TEAM}): ") or DEFAULT_PLAYERS_PER_TEAM)
team_a = [input(f"Team A Player {i+1}: ") for i in range(num_players_a)]
num_players_b = int(input(f"Number of players in Team B (default {DEFAULT_PLAYERS_PER_TEAM}): ") or DEFAULT_PLAYERS_PER_TEAM)
team_b = [input(f"Team B Player {i+1}: ") for i in range(num_players_b)]

first_batting = input("Who bats first? Enter 'A' or 'B': ").upper()
if first_batting == 'A':
    batting_team_first, bowling_team_first = team_a, team_b
    batting_team_second, bowling_team_second = team_b, team_a
else:
    batting_team_first, bowling_team_first = team_b, team_a
    batting_team_second, bowling_team_second = team_a, team_b

# ---------------- Stats ----------------
def init_batting_stats(team):
    return {player: {"runs":0,"balls":0,"fours":0,"sixes":0,"doubles":0,"out_by":None,"over_out":None} for player in team}

def init_bowling_stats(team):
    return {player: {"balls":0,"runs":0,"wickets":0,"overs":0} for player in team}

def swap_strike(strikers):
    strikers[0], strikers[1] = strikers[1], strikers[0]

def calculate_run_rate(total_runs, total_balls):
    return round((total_runs / total_balls) * 6, 2) if total_balls else 0

def calculate_required_run_rate(target, runs_scored, balls_left):
    return round(((target - runs_scored)/balls_left)*6,2) if balls_left else 0

# ---------------- Ultra Console ----------------
def print_live_score(strikers, total_runs, wickets, overs_played, rr, extras):
    clear_console()
    print("-"*70)
    print(Fore.CYAN + f"Overs: {overs_played:.1f} | RR: {rr} | Extras: {sum(extras.values())}")
    batsmen_table = [
        [Fore.GREEN + strikers[0].name, "Runs: " + str(strikers[0].stats['runs']), "Balls: " + str(strikers[0].stats['balls'])],
        [Fore.MAGENTA + strikers[1].name, "Runs: " + str(strikers[1].stats['runs']), "Balls: " + str(strikers[1].stats['balls'])]
    ]
    print(tabulate(batsmen_table, headers=["Batsman","Score","Balls"], tablefmt="fancy_grid"))
    print(Fore.RED + Style.BRIGHT + f"Total: {total_runs}/{wickets}")
    print("-"*70 + "\n")

def ball_commentary(striker_name, bowler_name, outcome):
    if "WICKET" in outcome:
        print(Fore.RED + Style.BRIGHT + f"{striker_name} is OUT! Bowled by {bowler_name}")
    elif "Runs: 6" in outcome:
        print(Fore.GREEN + Style.BRIGHT + f"SIX! {striker_name} clears the boundary off {bowler_name}")
    elif "Runs: 4" in outcome:
        print(Fore.BLUE + Style.BRIGHT + f"FOUR! {striker_name} drives it off {bowler_name}")
    elif "no-ball" in outcome:
        print(Fore.YELLOW + Style.BRIGHT + f"NO-BALL by {bowler_name}! Free-hit next delivery!")
    elif "wide" in outcome:
        print(Fore.YELLOW + f"WIDE BALL by {bowler_name}")
    else:
        print(Fore.WHITE + f"{striker_name} scores {outcome.split('Runs: ')[-1]} run(s) off {bowler_name}")

# ---------------- Word Report ----------------
def write_word_innings(match_name, innings_num, batting_team, bowling_team, batting_stats, bowling_stats, extras, ball_log, total_runs, wickets, overs_played, fall_of_wickets):
    doc = Document()
    doc.add_heading(f"Cricket Match: {match_name}", 0)
    doc.add_paragraph(f"Innings {innings_num} - Batting: {', '.join(batting_team)} | Bowling: {', '.join(bowling_team)}")
    doc.add_paragraph(f"Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    doc.add_paragraph(f"Total Overs: {overs_played:.1f}")

    # Extras
    total_extras = sum(extras.values())
    doc.add_heading("Extras", level=1)
    p_extras = doc.add_paragraph()
    for key in ['wide','no-ball','bye','leg-bye']:
        p_extras.add_run(f"{key.capitalize()}: {extras[key]}, ").font.color.rgb = RGBColor(255,140,0)
    p_extras.add_run(f"Total Extras: {total_extras}").font.color.rgb = RGBColor(255,140,0)

    # Batting
    doc.add_heading("Batting Summary", level=1)
    table = doc.add_table(rows=1, cols=7)
    table.style = 'Table Grid'
    headers = ['Player','Runs','Balls','Fours','Sixes','Doubles','Out By']
    for i, h in enumerate(headers):
        table.rows[0].cells[i].text = h
        for p in table.rows[0].cells[i].paragraphs: p.runs[0].font.bold = True
    for player, stats in batting_stats.items():
        row = table.add_row().cells
        row[0].text = player
        row[1].text = str(stats['runs'])
        row[2].text = str(stats['balls'])
        row[3].text = str(stats['fours'])
        row[4].text = str(stats['sixes'])
        row[5].text = str(stats['doubles'])
        row[6].text = stats['out_by'] if stats['out_by'] else "Not Out"

    # Bowling
    doc.add_heading("Bowling Summary", level=1)
    table_bowl = doc.add_table(rows=1, cols=4)
    table_bowl.style = 'Table Grid'
    hdr = ['Bowler','Overs','Runs','Wickets']
    for i, h in enumerate(hdr):
        table_bowl.rows[0].cells[i].text = h
        for p in table_bowl.rows[0].cells[i].paragraphs: p.runs[0].font.bold = True
    for player, stats in bowling_stats.items():
        row = table_bowl.add_row().cells
        row[0].text = player
        row[1].text = str(stats['overs'])
        row[2].text = str(stats['runs'])
        row[3].text = str(stats['wickets'])

    # Total Score
    rr = calculate_run_rate(total_runs, overs_played*6)
    doc.add_heading("Total Score", level=1)
    doc.add_paragraph(f"{total_runs}/{wickets} in {overs_played:.1f} overs | RR: {rr}")

    # Fall of wickets
    doc.add_heading("Fall of Wickets", level=1)
    for idx, fow in enumerate(fall_of_wickets,1):
        doc.add_paragraph(f"{idx}. {fow}")

    # Ball-by-ball
    doc.add_heading("Ball-by-Ball Log", level=1)
    for entry in ball_log:
        p = doc.add_paragraph()
        color = None
        if "WICKET" in entry: color = RGBColor(255,0,0)
        elif "Runs: 4" in entry: color = RGBColor(0,0,255)
        elif "Runs: 6" in entry: color = RGBColor(0,128,0)
        elif any(x in entry.lower() for x in ["extra","wide","no-ball","bye","leg-bye"]): color = RGBColor(255,140,0)
        r = p.add_run(entry)
        if color: r.font.color.rgb = color
        r.font.size = Pt(10)

    doc.save(f"{filename_base}_Innings{innings_num}.docx")

# ---------------- Player ----------------
class Player:
    def __init__(self, name, stats):
        self.name = name
        self.stats = stats

# ---------------- Play Innings ----------------
def play_innings(batting_team_names, bowling_team_names, total_overs, innings_num, target=None):
    batting_stats = init_batting_stats(batting_team_names)
    bowling_stats = init_bowling_stats(bowling_team_names)
    extras = {"wide":0,"no-ball":0,"bye":0,"leg-bye":0}
    batsmen_played = []
    ball_log = []
    fall_of_wickets = []

    batting_players = [Player(name, batting_stats[name]) for name in batting_team_names]
    bowling_players = [Player(name, bowling_stats[name]) for name in bowling_team_names]
    bowler_overs_count = {b.name:0 for b in bowling_players}

    # Opening batsmen
    print("Select two opening batsmen:")
    for i, p in enumerate(batting_players): print(f"{i+1}: {p.name}")
    while True:
        striker_index = int(input("First striker number: "))-1
        non_striker_index = int(input("Second striker number: "))-1
        if striker_index != non_striker_index: break
        print("Striker and non-striker cannot be the same.")
    strikers = [batting_players[striker_index], batting_players[non_striker_index]]
    batsmen_played.extend([p.name for p in strikers])

    wickets = 0
    over_count = 0
    ball_in_over = 0
    previous_bowler = None

    while wickets < len(batting_players) and over_count < total_overs:
        if ball_in_over==0:
            print("\nSelect bowler:")
            for i,p in enumerate(bowling_players):
                print(f"{i+1}: {p.name} | Overs bowled: {bowler_overs_count[p.name]}")
            while True:
                bowler_index = int(input("Bowler number: "))-1
                current_bowler = bowling_players[bowler_index]
                if current_bowler.name==previous_bowler: print("Cannot bowl consecutive overs.")
                elif bowler_overs_count[current_bowler.name]>=MAX_OVERS_PER_BOWLER: print("Bowler max overs reached.")
                else: break
            previous_bowler = current_bowler.name

        display_over_str = f"{over_count}.{ball_in_over+1}"
        print(f"\nOver {display_over_str} | Striker: {strikers[0].name} | Bowler: {current_bowler.name}")

        action = input("Enter outcome (0,1,2,3,4,6,W,runout,wide,no-ball,bye,leg-bye): ").lower()
        log_entry = f"Over {display_over_str} | {strikers[0].name} vs {current_bowler.name}: "

        if action in ['w','runout']:
            wickets +=1
            current_bowler.stats['wickets'] +=1
            current_bowler.stats['balls'] +=1
            log_entry += f"WICKET ({action.upper()})"
            remaining = [p for p in batting_players if p.name not in batsmen_played]
            if remaining:
                print("Select next batsman:")
                for i,p in enumerate(remaining): print(f"{i+1}: {p.name}")
                while True:
                    idx = int(input("Batsman number: "))-1
                    if 0<=idx<len(remaining):
                        strikers[0] = remaining[idx]
                        batsmen_played.append(strikers[0].name)
                        break
                    print("Invalid choice.")
            fall_of_wickets.append(f"{strikers[0].name}-{sum([p.stats['runs'] for p in batting_players])+sum(extras.values())} ({action.upper()})")
            ball_in_over +=1

        elif action in ['wide','no-ball','bye','leg-bye']:
            extras[action]+=1
            if action not in ['wide','no-ball']: ball_in_over+=1
            log_entry += f"Extra: {action.upper()}"
            if action=='no-ball': print(Fore.YELLOW+"FREE-HIT! Next delivery cannot be out (except runout).")

        else:
            try:
                runs = int(action)
                strikers[0].stats['runs']+=runs
                strikers[0].stats['balls']+=1
                current_bowler.stats['runs']+=runs
                current_bowler.stats['balls']+=1
                if runs==4: strikers[0].stats['fours']+=1
                if runs==6: strikers[0].stats['sixes']+=1
                if runs==2: strikers[0].stats['doubles']+=1
                log_entry += f"Runs: {runs}"
                ball_in_over+=1
                if runs%2==1: swap_strike(strikers)
            except: print("Invalid input"); continue

        ball_log.append(log_entry)
        total_runs = sum([p.stats['runs'] for p in batting_players])+sum(extras.values())
        rr = calculate_run_rate(total_runs, over_count*6+ball_in_over)
        ball_commentary(strikers[0].name, current_bowler.name, log_entry)
        print_live_score(strikers, total_runs, wickets, over_count+ball_in_over/6, rr, extras)

        if ball_in_over==6:
            over_count+=1
            ball_in_over=0
            bowler_overs_count[current_bowler.name]+=1
            current_bowler.stats['overs']+=1
            swap_strike(strikers)
            print(Fore.CYAN + Style.BRIGHT + f"--- Over {over_count} Complete ---")

        if target and total_runs>=target: break

    overs_played = over_count + ball_in_over/6
    write_word_innings(match_name, innings_num, [p.name for p in batting_players], [p.name for p in bowling_players],
                       batting_stats, bowling_stats, extras, ball_log, total_runs, wickets, overs_played, fall_of_wickets)
    return total_runs, wickets, batting_stats, bowling_stats, extras, ball_log, overs_played, fall_of_wickets

# ---------------- Match ----------------
first_total, first_wickets, first_batting_stats, first_bowling_stats, first_extras, first_log, first_overs_played, first_fow = play_innings(batting_team_first, bowling_team_first, total_overs, 1)
print("\n--- Second Innings ---")
target = first_total+1
second_total, second_wickets, second_batting_stats, second_bowling_stats, second_extras, second_log, second_overs_played, second_fow = play_innings(batting_team_second, bowling_team_second, total_overs, 2, target=target)

winner = "Team 2" if second_total>=target and first_batting=='A' else "Team 1" if second_total>=target else "Team 1" if first_batting=='A' else "Team 2"
print(Fore.MAGENTA + Style.BRIGHT + f"\n--- Match Complete --- Winner: {winner} ---")
