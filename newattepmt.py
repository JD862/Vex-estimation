import openpyxl

# Load an .xlsx file
def get_tw(team_name):
    path = "Vex_TW_Results.xlsx"
    wb = openpyxl.load_workbook(path)
    tw = wb.active
    team_scores = []
    for col in range (3, 5):
        for i in range(2, tw.max_row - 9):
            if tw.cell(row = i, column = col).value == team_name:
                team_scores.append(int(tw.cell(row = i, column = col + 2).value))

    avg = round(sum(team_scores)/len(team_scores), 2)

    mad = 0
    for i in range (len(team_scores)):
        mad = mad + abs(team_scores[i] - avg)

    mad = round(mad/len(team_scores), 2)

    return avg, mad


def get_skills(team_name):

    path = "Vex_Skills_Results.xlsx"
    wb = openpyxl.load_workbook(path)
    sk = wb.active

    team_skills = 0
    for i in range(2, sk.max_row):
        team_check = sk.cell(row = i, column = 2).value
        team_score = int(sk.cell(row = i, column = 5).value)
        if team_check == team_name and i % 2 == 0 and team_score > team_skills:
            team_skills = team_score

    return team_skills              

def est(t1, t2):
    # skills*0.75 + 0.6(tw * (6/25)) +0 .4/2 + 110
    team_total_tw1, mad1 = get_tw(t1)
    team_total_tw2, mad2 = get_tw(t2)
    team_skills1 = get_skills(t1)
    team_skills2 = get_skills(t2)

    constants = {
        "skills": 0.6,
        "tw": 0.65,
    }

    score1 = (team_skills1 * constants["skills"]) + (constants["tw"] * (team_total_tw1))/2
    score2 = (team_skills2 * constants["skills"]) + (constants["tw"] * (team_total_tw2))/2
    print(round((score1 + score2) * 0.7, 2), t1, t2, end = " ")

    return round((score1 + score2) * 0.7, 2)


path = "Vex_TW_Results.xlsx"
wb = openpyxl.load_workbook(path)
tw = wb.active
acc_team_scores = []
est_scores = []
differences = []
for i in range (tw.max_row - 114, tw.max_row + 1):
    acc_team_scores.append(int(tw.cell(row = i, column = 5).value))
    est_scores.append(est(str(tw.cell(row = i, column = 3).value), str(tw.cell(row = i, column = 4).value)))
    print(acc_team_scores[-1])
    differences.append((float(est_scores[-1]) - float(acc_team_scores[-1])))

print("Average difference:", round(sum(differences)/len(differences), 2))
