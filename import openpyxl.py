import openpyxl

# Load an .xlsx file
def get_tw():
    path = "Vex_TW_Results.xlsx"
    wb = openpyxl.load_workbook(path)
    tw = wb.active
    team_total_tw = {}
    team_num_matches = {}
    for col in range (3, 5):
        for i in range(2, tw.max_row - 9):
            team_name = tw.cell(row = i, column = col).value
            team_score = int(tw.cell(row = i, column = col + 2).value)

            if team_name not in team_total_tw:
                team_total_tw[team_name] = 0
                team_num_matches[team_name] = 0

            team_total_tw[team_name] += team_score
            team_num_matches[team_name] += 1
                

    team_total_tw = dict(sorted(team_total_tw.items(), key=lambda item: item[1], reverse=True))


    for i in range(len(team_total_tw)):
        team_name = list(team_total_tw)[i]

        team_total_tw[team_name] = round(team_total_tw[team_name] / team_num_matches[team_name])

    return team_total_tw



def get_skills():

    path = "Vex_Skills_Results.xlsx"
    wb = openpyxl.load_workbook(path)
    sk = wb.active

    team_skills = {}
    for i in range(2, sk.max_row):
        team_name = sk.cell(row = i, column = 2).value
        team_score = int(sk.cell(row = i, column = 5).value)
        if team_name not in team_skills:
            team_skills[team_name] = 0
        if i % 2 == 0:
            team_skills[team_name] = team_score

    team_skills = dict(sorted(team_skills.items(), key=lambda item: item[1], reverse=True))

    return team_skills

def est():
    t1, t2 = input("Enter the two teams: ").split(" ")
    # skills*0.75 + 0.6(tw * (6/25)) +0 .4/2 + 110
    team_total_tw = get_tw()
    team_skills = get_skills()

    constants = {
        "Skills Reduction": 0.75,
        "Amt carried": 0.6,
    }
    v1s = team_skills[t1] * constants["Skills Reduction"]
    v1t = team_total_tw[t1] * ((list(team_total_tw.keys()).index(t1))/len(team_total_tw))
    v1 = (team_skills[t1] * constants["Skills Reduction"] + (constants["Amt carried"] - constants["Amt carried"]) * (team_total_tw[t1] * ((list(team_total_tw.keys()).index(t1))/len(team_total_tw)))/2 + 110
    v2 = (team_skills[t2] * constants["Skills Reduction"] + constants["Amt carried"] * (team_total_tw[t2] * ((list(team_total_tw.keys()).index(t2))/len(team_total_tw))) - constants["Amt carried"])/2 + 110

    return (v1 + v2)

print(est())