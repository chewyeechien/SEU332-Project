"""300 personas and a rule-based Public Goods Game: 60 groups of 5, 10 rounds.

Output: ai_agents_pgg.xlsx  (one Excel file with 3 sheets)
    population   - the 300 AI agents
    pgg_results  - every agent's decision in every round
    pgg_summary  - one row per agent (average contribution, total payoff)
    results_tables - the result tables printed on screen (by round, overall, by greed, by fear)

Needs openpyxl once:  pip install openpyxl
"""
import random
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# ----- Personas 1 to 100 -----
Sofia = {"id": 1, "name": "Sofia", "age_group": "21-23", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 3}
Dylan = {"id": 2, "name": "Dylan", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 2, "fear_scale": 5}
Ana = {"id": 3, "name": "Ana", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 1}
Kim = {"id": 4, "name": "Kim", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 1, "fear_scale": 3}
Julia = {"id": 5, "name": "Julia", "age_group": "24-26", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 4}
Jeremy = {"id": 6, "name": "Jeremy", "age_group": "21-23", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 3}
Eva = {"id": 7, "name": "Eva", "age_group": "18-20", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 4, "fear_scale": 1}
Dennis = {"id": 8, "name": "Dennis", "age_group": "18-20", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 0, "fear_scale": 5}
Aiden = {"id": 9, "name": "Aiden", "age_group": "21-23", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 3}
Connor = {"id": 10, "name": "Connor", "age_group": "18-20", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 0}
Rohan = {"id": 11, "name": "Rohan", "age_group": "18-20", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 0}
Anita = {"id": 12, "name": "Anita", "age_group": "21-23", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 5}
Angela = {"id": 13, "name": "Angela", "age_group": "21-23", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 0}
Daniel = {"id": 14, "name": "Daniel", "age_group": "21-23", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 5}
Javier = {"id": 15, "name": "Javier", "age_group": "21-23", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 0}
John = {"id": 16, "name": "John", "age_group": "18-20", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 1}
Victoria = {"id": 17, "name": "Victoria", "age_group": "18-20", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 5, "fear_scale": 4}
Andre = {"id": 18, "name": "Andre", "age_group": "24-26", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 3, "fear_scale": 2}
Iris = {"id": 19, "name": "Iris", "age_group": "24-26", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 0, "fear_scale": 2}
Ivan = {"id": 20, "name": "Ivan", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 0}
Ximena = {"id": 21, "name": "Ximena", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 3}
Rina = {"id": 22, "name": "Rina", "age_group": "21-23", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 2, "fear_scale": 2}
Jay = {"id": 23, "name": "Jay", "age_group": "24-26", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 1, "fear_scale": 3}
Serena = {"id": 24, "name": "Serena", "age_group": "24-26", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 4}
Lara = {"id": 25, "name": "Lara", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 1}
Adrian = {"id": 26, "name": "Adrian", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 0}
Gemma = {"id": 27, "name": "Gemma", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 4}
Vikram = {"id": 28, "name": "Vikram", "age_group": "24-26", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 1, "fear_scale": 3}
Michelle = {"id": 29, "name": "Michelle", "age_group": "24-26", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 4}
Gina = {"id": 30, "name": "Gina", "age_group": "24-26", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 1}
Gabriel = {"id": 31, "name": "Gabriel", "age_group": "21-23", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 1}
Jason = {"id": 32, "name": "Jason", "age_group": "18-20", "gender": "Male", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 2, "fear_scale": 3}
Mia = {"id": 33, "name": "Mia", "age_group": "21-23", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 3}
Yvonne = {"id": 34, "name": "Yvonne", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 0, "fear_scale": 0}
Sasha = {"id": 35, "name": "Sasha", "age_group": "18-20", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 2, "fear_scale": 1}
Omar = {"id": 36, "name": "Omar", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 5, "fear_scale": 4}
Darren = {"id": 37, "name": "Darren", "age_group": "18-20", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 4, "fear_scale": 4}
Natalie = {"id": 38, "name": "Natalie", "age_group": "24-26", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 0, "fear_scale": 1}
Mila = {"id": 39, "name": "Mila", "age_group": "21-23", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 5, "fear_scale": 1}
Keith = {"id": 40, "name": "Keith", "age_group": "18-20", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 3}
Ava = {"id": 41, "name": "Ava", "age_group": "21-23", "gender": "Prefer not to say", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 2}
Sophie = {"id": 42, "name": "Sophie", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 2}
Elijah = {"id": 43, "name": "Elijah", "age_group": "18-20", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 3}
Olivia = {"id": 44, "name": "Olivia", "age_group": "21-23", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 5, "fear_scale": 4}
Chris = {"id": 45, "name": "Chris", "age_group": "21-23", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 4, "fear_scale": 5}
Lina = {"id": 46, "name": "Lina", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 1}
Neha = {"id": 47, "name": "Neha", "age_group": "18-20", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 4, "fear_scale": 0}
Isaac = {"id": 48, "name": "Isaac", "age_group": "18-20", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 5, "fear_scale": 2}
Carlos = {"id": 49, "name": "Carlos", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 0, "fear_scale": 4}
Ayaan = {"id": 50, "name": "Ayaan", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 3}
Jin = {"id": 51, "name": "Jin", "age_group": "18-20", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 2, "fear_scale": 5}
Liam = {"id": 52, "name": "Liam", "age_group": "24-26", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 5, "fear_scale": 3}
Xavier = {"id": 53, "name": "Xavier", "age_group": "24-26", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 2}
Pierre = {"id": 54, "name": "Pierre", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 4, "fear_scale": 4}
Deepa = {"id": 55, "name": "Deepa", "age_group": "24-26", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 5, "fear_scale": 0}
Irene = {"id": 56, "name": "Irene", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 1}
Zane = {"id": 57, "name": "Zane", "age_group": "18-20", "gender": "Male", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 3, "fear_scale": 1}
Vincent = {"id": 58, "name": "Vincent", "age_group": "18-20", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 3}
Maria = {"id": 59, "name": "Maria", "age_group": "24-26", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 2, "fear_scale": 0}
Richard = {"id": 60, "name": "Richard", "age_group": "18-20", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 2}
Ian = {"id": 61, "name": "Ian", "age_group": "21-23", "gender": "Male", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 4}
Claire = {"id": 62, "name": "Claire", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 1, "fear_scale": 2}
Ibrahim = {"id": 63, "name": "Ibrahim", "age_group": "21-23", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 5}
Heidi = {"id": 64, "name": "Heidi", "age_group": "21-23", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 2, "fear_scale": 0}
Derek = {"id": 65, "name": "Derek", "age_group": "18-20", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 0, "fear_scale": 2}
Melissa = {"id": 66, "name": "Melissa", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 2, "fear_scale": 0}
Eric = {"id": 67, "name": "Eric", "age_group": "24-26", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 0}
Mohamed = {"id": 68, "name": "Mohamed", "age_group": "18-20", "gender": "Male", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 1, "fear_scale": 2}
Summer = {"id": 69, "name": "Summer", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 4, "fear_scale": 2}
Celine = {"id": 70, "name": "Celine", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 2, "fear_scale": 4}
Martin = {"id": 71, "name": "Martin", "age_group": "18-20", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 0, "fear_scale": 5}
Anthony = {"id": 72, "name": "Anthony", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 4}
Luis = {"id": 73, "name": "Luis", "age_group": "18-20", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 0, "fear_scale": 2}
Travis = {"id": 74, "name": "Travis", "age_group": "21-23", "gender": "Prefer not to say", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 4}
Colin = {"id": 75, "name": "Colin", "age_group": "24-26", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 0}
Kelly = {"id": 76, "name": "Kelly", "age_group": "18-20", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 5, "fear_scale": 5}
Neil = {"id": 77, "name": "Neil", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 5}
Eli = {"id": 78, "name": "Eli", "age_group": "18-20", "gender": "Male", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 1}
Tina = {"id": 79, "name": "Tina", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 5}
Joel = {"id": 80, "name": "Joel", "age_group": "18-20", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 0, "fear_scale": 5}
Valerie = {"id": 81, "name": "Valerie", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 2}
Erin = {"id": 82, "name": "Erin", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 5}
Marina = {"id": 83, "name": "Marina", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 4}
Yuki = {"id": 84, "name": "Yuki", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 4}
Bryce = {"id": 85, "name": "Bryce", "age_group": "21-23", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 4, "fear_scale": 5}
Dina = {"id": 86, "name": "Dina", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 2, "fear_scale": 3}
Miguel = {"id": 87, "name": "Miguel", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 5, "fear_scale": 5}
Grace = {"id": 88, "name": "Grace", "age_group": "18-20", "gender": "Prefer not to say", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 3, "fear_scale": 2}
Robert = {"id": 89, "name": "Robert", "age_group": "24-26", "gender": "Male", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 2}
Owen = {"id": 90, "name": "Owen", "age_group": "18-20", "gender": "Prefer not to say", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 5, "fear_scale": 2}
Pamela = {"id": 91, "name": "Pamela", "age_group": "18-20", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 0, "fear_scale": 3}
Andrew = {"id": 92, "name": "Andrew", "age_group": "18-20", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 3}
Edward = {"id": 93, "name": "Edward", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 5}
Rebecca = {"id": 94, "name": "Rebecca", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 2}
Alicia = {"id": 95, "name": "Alicia", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 2}
Rachel = {"id": 96, "name": "Rachel", "age_group": "18-20", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 2}
Gavin = {"id": 97, "name": "Gavin", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 1}
Ivy = {"id": 98, "name": "Ivy", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 1, "fear_scale": 0}
Teresa = {"id": 99, "name": "Teresa", "age_group": "21-23", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 0, "fear_scale": 2}
Ursula = {"id": 100, "name": "Ursula", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 0, "fear_scale": 5}


# ----- Personas 101 to 200 -----
Diana = {"id": 101, "name": "Diana", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 0, "fear_scale": 2}
Layla = {"id": 102, "name": "Layla", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 2, "fear_scale": 5}
Yusuf = {"id": 103, "name": "Yusuf", "age_group": "24-26", "gender": "Male", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 2, "fear_scale": 5}
Tracy = {"id": 104, "name": "Tracy", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 3}
Ravi = {"id": 105, "name": "Ravi", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 4}
Matteo = {"id": 106, "name": "Matteo", "age_group": "24-26", "gender": "Male", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 0}
June = {"id": 107, "name": "June", "age_group": "18-20", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 4, "fear_scale": 1}
Lena = {"id": 108, "name": "Lena", "age_group": "18-20", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 2, "fear_scale": 0}
Mark = {"id": 109, "name": "Mark", "age_group": "21-23", "gender": "Male", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 0, "fear_scale": 4}
Joanna = {"id": 110, "name": "Joanna", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 2, "fear_scale": 2}
Carmen = {"id": 111, "name": "Carmen", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 5}
Emma = {"id": 112, "name": "Emma", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 5}
Vivian = {"id": 113, "name": "Vivian", "age_group": "21-23", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 1, "fear_scale": 2}
Yan = {"id": 114, "name": "Yan", "age_group": "24-26", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 5, "fear_scale": 3}
Noah = {"id": 115, "name": "Noah", "age_group": "21-23", "gender": "Male", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 5}
Laura = {"id": 116, "name": "Laura", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 4, "fear_scale": 4}
Ken = {"id": 117, "name": "Ken", "age_group": "18-20", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 0, "fear_scale": 0}
Ruby = {"id": 118, "name": "Ruby", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 5}
Nora = {"id": 119, "name": "Nora", "age_group": "18-20", "gender": "Prefer not to say", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 2, "fear_scale": 2}
Lily = {"id": 120, "name": "Lily", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 1, "fear_scale": 1}
Jasmine = {"id": 121, "name": "Jasmine", "age_group": "24-26", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 4}
Oscar = {"id": 122, "name": "Oscar", "age_group": "21-23", "gender": "Male", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 2, "fear_scale": 3}
Ricardo = {"id": 123, "name": "Ricardo", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 5, "fear_scale": 1}
Hui = {"id": 124, "name": "Hui", "age_group": "18-20", "gender": "Prefer not to say", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 4}
Samir = {"id": 125, "name": "Samir", "age_group": "24-26", "gender": "Male", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 3}
Paige = {"id": 126, "name": "Paige", "age_group": "18-20", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 3, "fear_scale": 3}
Kamal = {"id": 127, "name": "Kamal", "age_group": "21-23", "gender": "Male", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 1}
Julian = {"id": 128, "name": "Julian", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 3, "fear_scale": 0}
Violet = {"id": 129, "name": "Violet", "age_group": "18-20", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 4, "fear_scale": 2}
Devi = {"id": 130, "name": "Devi", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 3, "fear_scale": 4}
Brandon = {"id": 131, "name": "Brandon", "age_group": "21-23", "gender": "Prefer not to say", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 2, "fear_scale": 1}
Chloe = {"id": 132, "name": "Chloe", "age_group": "21-23", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 2, "fear_scale": 2}
Maya = {"id": 133, "name": "Maya", "age_group": "24-26", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 1, "fear_scale": 3}
Victor = {"id": 134, "name": "Victor", "age_group": "21-23", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 1}
Susan = {"id": 135, "name": "Susan", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 4}
Jane = {"id": 136, "name": "Jane", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 3, "fear_scale": 1}
Logan = {"id": 137, "name": "Logan", "age_group": "21-23", "gender": "Male", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 3, "fear_scale": 1}
Dana = {"id": 138, "name": "Dana", "age_group": "24-26", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 5}
Wei = {"id": 139, "name": "Wei", "age_group": "24-26", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 1, "fear_scale": 4}
Harvey = {"id": 140, "name": "Harvey", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 0, "fear_scale": 3}
Michael = {"id": 141, "name": "Michael", "age_group": "18-20", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 5}
Vera = {"id": 142, "name": "Vera", "age_group": "21-23", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 0, "fear_scale": 5}
Yi = {"id": 143, "name": "Yi", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 4}
Elisa = {"id": 144, "name": "Elisa", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 5, "fear_scale": 1}
Kyle = {"id": 145, "name": "Kyle", "age_group": "18-20", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 0, "fear_scale": 4}
Adam = {"id": 146, "name": "Adam", "age_group": "24-26", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 1}
Brian = {"id": 147, "name": "Brian", "age_group": "21-23", "gender": "Male", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 0}
Xin = {"id": 148, "name": "Xin", "age_group": "18-20", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 2, "fear_scale": 3}
Reza = {"id": 149, "name": "Reza", "age_group": "21-23", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 2, "fear_scale": 2}
Haruto = {"id": 150, "name": "Haruto", "age_group": "18-20", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 2}
Tasha = {"id": 151, "name": "Tasha", "age_group": "21-23", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 2, "fear_scale": 0}
Farid = {"id": 152, "name": "Farid", "age_group": "18-20", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 1}
Rafael = {"id": 153, "name": "Rafael", "age_group": "24-26", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 0}
Scott = {"id": 154, "name": "Scott", "age_group": "18-20", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 3, "fear_scale": 1}
Tyler = {"id": 155, "name": "Tyler", "age_group": "18-20", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 2, "fear_scale": 4}
Aaron = {"id": 156, "name": "Aaron", "age_group": "21-23", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 0}
Nurul = {"id": 157, "name": "Nurul", "age_group": "24-26", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 5}
Justin = {"id": 158, "name": "Justin", "age_group": "24-26", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 3, "fear_scale": 0}
Daisy = {"id": 159, "name": "Daisy", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 1, "fear_scale": 1}
Kai = {"id": 160, "name": "Kai", "age_group": "21-23", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 0}
Blake = {"id": 161, "name": "Blake", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 1, "fear_scale": 5}
Felix = {"id": 162, "name": "Felix", "age_group": "18-20", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 2, "fear_scale": 2}
William = {"id": 163, "name": "William", "age_group": "21-23", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 4}
David = {"id": 164, "name": "David", "age_group": "21-23", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 5, "fear_scale": 2}
Mira = {"id": 165, "name": "Mira", "age_group": "24-26", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 3}
Imran = {"id": 166, "name": "Imran", "age_group": "24-26", "gender": "Male", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 2}
Shanice = {"id": 167, "name": "Shanice", "age_group": "24-26", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 0}
Kevin = {"id": 168, "name": "Kevin", "age_group": "18-20", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 1}
Qian = {"id": 169, "name": "Qian", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 3, "fear_scale": 2}
Lucy = {"id": 170, "name": "Lucy", "age_group": "21-23", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 5, "fear_scale": 3}
George = {"id": 171, "name": "George", "age_group": "18-20", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 0}
Boris = {"id": 172, "name": "Boris", "age_group": "21-23", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 1}
Aisha = {"id": 173, "name": "Aisha", "age_group": "21-23", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 2}
Maddie = {"id": 174, "name": "Maddie", "age_group": "24-26", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 3}
Shawn = {"id": 175, "name": "Shawn", "age_group": "18-20", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 5}
Francis = {"id": 176, "name": "Francis", "age_group": "21-23", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 1}
Elena = {"id": 177, "name": "Elena", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 3, "fear_scale": 2}
Rose = {"id": 178, "name": "Rose", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 3, "fear_scale": 5}
Kavya = {"id": 179, "name": "Kavya", "age_group": "24-26", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "At least RM1700", "greed_scale": 2, "fear_scale": 3}
Aria = {"id": 180, "name": "Aria", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 4}
Ashley = {"id": 181, "name": "Ashley", "age_group": "24-26", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "At least RM1700", "greed_scale": 2, "fear_scale": 5}
Joshua = {"id": 182, "name": "Joshua", "age_group": "21-23", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 5, "fear_scale": 0}
Anna = {"id": 183, "name": "Anna", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 3}
Sara = {"id": 184, "name": "Sara", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 3, "fear_scale": 3}
Mei = {"id": 185, "name": "Mei", "age_group": "24-26", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 4}
Marcus = {"id": 186, "name": "Marcus", "age_group": "24-26", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 1, "fear_scale": 5}
Theo = {"id": 187, "name": "Theo", "age_group": "21-23", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 0, "fear_scale": 5}
Zoe = {"id": 188, "name": "Zoe", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 4}
Jose = {"id": 189, "name": "Jose", "age_group": "21-23", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 1, "fear_scale": 0}
Grant = {"id": 190, "name": "Grant", "age_group": "18-20", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 2, "fear_scale": 0}
Elaine = {"id": 191, "name": "Elaine", "age_group": "18-20", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 4, "fear_scale": 2}
Ethan = {"id": 192, "name": "Ethan", "age_group": "24-26", "gender": "Male", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 1, "fear_scale": 4}
Leo = {"id": 193, "name": "Leo", "age_group": "18-20", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 3, "fear_scale": 0}
Cameron = {"id": 194, "name": "Cameron", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 5, "fear_scale": 1}
Lucas = {"id": 195, "name": "Lucas", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 3, "fear_scale": 1}
Lydia = {"id": 196, "name": "Lydia", "age_group": "21-23", "gender": "Prefer not to say", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 3}
Fiona = {"id": 197, "name": "Fiona", "age_group": "24-26", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 5}
Quinn = {"id": 198, "name": "Quinn", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 1}
Nicole = {"id": 199, "name": "Nicole", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 2, "fear_scale": 0}
Selena = {"id": 200, "name": "Selena", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 0, "fear_scale": 4}


# ----- Personas 201 to 300 -----
Ines = {"id": 201, "name": "Ines", "age_group": "21-23", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 4}
Tom = {"id": 202, "name": "Tom", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 1, "fear_scale": 5}
Hassan = {"id": 203, "name": "Hassan", "age_group": "18-20", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 0, "fear_scale": 0}
Ben = {"id": 204, "name": "Ben", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 0, "fear_scale": 4}
Henry = {"id": 205, "name": "Henry", "age_group": "24-26", "gender": "Male", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 4}
Raj = {"id": 206, "name": "Raj", "age_group": "24-26", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 0, "fear_scale": 4}
Vanessa = {"id": 207, "name": "Vanessa", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 2}
Hana = {"id": 208, "name": "Hana", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 3, "fear_scale": 2}
Sam = {"id": 209, "name": "Sam", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 2, "fear_scale": 4}
Zain = {"id": 210, "name": "Zain", "age_group": "24-26", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 3}
Wendy = {"id": 211, "name": "Wendy", "age_group": "21-23", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 2}
Emily = {"id": 212, "name": "Emily", "age_group": "24-26", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 0}
Emil = {"id": 213, "name": "Emil", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 0, "fear_scale": 0}
Tariq = {"id": 214, "name": "Tariq", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 0}
Bryan = {"id": 215, "name": "Bryan", "age_group": "21-23", "gender": "Male", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 2}
Siti = {"id": 216, "name": "Siti", "age_group": "18-20", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 0, "fear_scale": 3}
Sabrina = {"id": 217, "name": "Sabrina", "age_group": "18-20", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 4, "fear_scale": 1}
Yara = {"id": 218, "name": "Yara", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 5}
Peter = {"id": 219, "name": "Peter", "age_group": "18-20", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 2, "fear_scale": 5}
Mabel = {"id": 220, "name": "Mabel", "age_group": "24-26", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 2}
Shane = {"id": 221, "name": "Shane", "age_group": "18-20", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 0, "fear_scale": 5}
Sean = {"id": 222, "name": "Sean", "age_group": "21-23", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "Below RM1700", "greed_scale": 0, "fear_scale": 1}
Tiffany = {"id": 223, "name": "Tiffany", "age_group": "21-23", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 5, "fear_scale": 4}
Timothy = {"id": 224, "name": "Timothy", "age_group": "18-20", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 1}
Cora = {"id": 225, "name": "Cora", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 1}
Amelia = {"id": 226, "name": "Amelia", "age_group": "18-20", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 5, "fear_scale": 0}
Jocelyn = {"id": 227, "name": "Jocelyn", "age_group": "18-20", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 5, "fear_scale": 5}
Alice = {"id": 228, "name": "Alice", "age_group": "18-20", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 2, "fear_scale": 3}
Jamie = {"id": 229, "name": "Jamie", "age_group": "24-26", "gender": "Male", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 0}
Samantha = {"id": 230, "name": "Samantha", "age_group": "24-26", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 3}
Stella = {"id": 231, "name": "Stella", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 0, "fear_scale": 0}
Clara = {"id": 232, "name": "Clara", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 3}
Jonah = {"id": 233, "name": "Jonah", "age_group": "18-20", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 3, "fear_scale": 0}
Ella = {"id": 234, "name": "Ella", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 1, "fear_scale": 3}
Brianna = {"id": 235, "name": "Brianna", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 1}
Nathan = {"id": 236, "name": "Nathan", "age_group": "18-20", "gender": "Prefer not to say", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 2}
Sharon = {"id": 237, "name": "Sharon", "age_group": "18-20", "gender": "Prefer not to say", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 4}
Anya = {"id": 238, "name": "Anya", "age_group": "18-20", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 4, "fear_scale": 1}
Zul = {"id": 239, "name": "Zul", "age_group": "24-26", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 3}
Jordan = {"id": 240, "name": "Jordan", "age_group": "18-20", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 0, "fear_scale": 3}
Matthew = {"id": 241, "name": "Matthew", "age_group": "21-23", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 1}
Lauren = {"id": 242, "name": "Lauren", "age_group": "21-23", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 5}
Uma = {"id": 243, "name": "Uma", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 3}
Zara = {"id": 244, "name": "Zara", "age_group": "24-26", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 5, "fear_scale": 5}
Bella = {"id": 245, "name": "Bella", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 3, "fear_scale": 5}
Molly = {"id": 246, "name": "Molly", "age_group": "24-26", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 4}
Mason = {"id": 247, "name": "Mason", "age_group": "24-26", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 3, "fear_scale": 1}
Kayla = {"id": 248, "name": "Kayla", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 5, "fear_scale": 0}
Evan = {"id": 249, "name": "Evan", "age_group": "21-23", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 4}
Yasmin = {"id": 250, "name": "Yasmin", "age_group": "21-23", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 4}
Karen = {"id": 251, "name": "Karen", "age_group": "24-26", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 3}
Bianca = {"id": 252, "name": "Bianca", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 1}
Elliot = {"id": 253, "name": "Elliot", "age_group": "18-20", "gender": "Male", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 2}
Diego = {"id": 254, "name": "Diego", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "At least RM1700", "greed_scale": 1, "fear_scale": 5}
Damian = {"id": 255, "name": "Damian", "age_group": "18-20", "gender": "Prefer not to say", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 0, "fear_scale": 1}
Freya = {"id": 256, "name": "Freya", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 2, "fear_scale": 0}
Tara = {"id": 257, "name": "Tara", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 4, "fear_scale": 4}
Zahra = {"id": 258, "name": "Zahra", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 1, "fear_scale": 0}
Joseph = {"id": 259, "name": "Joseph", "age_group": "21-23", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "At least RM1700", "greed_scale": 5, "fear_scale": 3}
Alex = {"id": 260, "name": "Alex", "age_group": "18-20", "gender": "Male", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 3, "fear_scale": 4}
Marcel = {"id": 261, "name": "Marcel", "age_group": "21-23", "gender": "Male", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 1, "fear_scale": 4}
James = {"id": 262, "name": "James", "age_group": "21-23", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "No income", "greed_scale": 1, "fear_scale": 5}
Isabel = {"id": 263, "name": "Isabel", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 4, "fear_scale": 0}
Paul = {"id": 264, "name": "Paul", "age_group": "24-26", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 1, "fear_scale": 5}
Leah = {"id": 265, "name": "Leah", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 4, "fear_scale": 5}
Nina = {"id": 266, "name": "Nina", "age_group": "21-23", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "At least RM1700", "greed_scale": 2, "fear_scale": 1}
Ryan = {"id": 267, "name": "Ryan", "age_group": "24-26", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 0}
Thomas = {"id": 268, "name": "Thomas", "age_group": "24-26", "gender": "Male", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 2}
Carla = {"id": 269, "name": "Carla", "age_group": "24-26", "gender": "Female", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 4}
Hannah = {"id": 270, "name": "Hannah", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 2}
Philip = {"id": 271, "name": "Philip", "age_group": "24-26", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 2}
Eileen = {"id": 272, "name": "Eileen", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 5, "fear_scale": 5}
Amy = {"id": 273, "name": "Amy", "age_group": "21-23", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 3}
Priya = {"id": 274, "name": "Priya", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 5, "fear_scale": 0}
Naomi = {"id": 275, "name": "Naomi", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 1, "fear_scale": 4}
Willow = {"id": 276, "name": "Willow", "age_group": "18-20", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 3, "fear_scale": 2}
Kenji = {"id": 277, "name": "Kenji", "age_group": "18-20", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 1, "fear_scale": 0}
Luke = {"id": 278, "name": "Luke", "age_group": "21-23", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 0, "fear_scale": 0}
Linda = {"id": 279, "name": "Linda", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 3}
Abigail = {"id": 280, "name": "Abigail", "age_group": "21-23", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 2}
Rahul = {"id": 281, "name": "Rahul", "age_group": "21-23", "gender": "Male", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 3, "fear_scale": 4}
Patrick = {"id": 282, "name": "Patrick", "age_group": "21-23", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 2, "fear_scale": 2}
Rosa = {"id": 283, "name": "Rosa", "age_group": "24-26", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 2}
Nicholas = {"id": 284, "name": "Nicholas", "age_group": "21-23", "gender": "Male", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 2, "fear_scale": 3}
Jade = {"id": 285, "name": "Jade", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "Below RM1700", "greed_scale": 2, "fear_scale": 1}
Orla = {"id": 286, "name": "Orla", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "Below RM1700", "greed_scale": 3, "fear_scale": 3}
Kiara = {"id": 287, "name": "Kiara", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 0, "fear_scale": 3}
Alan = {"id": 288, "name": "Alan", "age_group": "24-26", "gender": "Male", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 0, "fear_scale": 0}
Nadine = {"id": 289, "name": "Nadine", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "No income", "greed_scale": 2, "fear_scale": 1}
Jack = {"id": 290, "name": "Jack", "age_group": "21-23", "gender": "Male", "field_of_study": "Arts, Humanities & Social Sciences", "income_range": "At least RM1700", "greed_scale": 3, "fear_scale": 1}
Farah = {"id": 291, "name": "Farah", "age_group": "18-20", "gender": "Female", "field_of_study": "Pure & Applied Sciences", "income_range": "At least RM1700", "greed_scale": 3, "fear_scale": 5}
Megan = {"id": 292, "name": "Megan", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 0, "fear_scale": 0}
Faith = {"id": 293, "name": "Faith", "age_group": "18-20", "gender": "Female", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "Below RM1700", "greed_scale": 4, "fear_scale": 4}
Min = {"id": 294, "name": "Min", "age_group": "21-23", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 2, "fear_scale": 5}
Jia = {"id": 295, "name": "Jia", "age_group": "24-26", "gender": "Female", "field_of_study": "Engineering & Built Environment", "income_range": "No income", "greed_scale": 0, "fear_scale": 3}
Steven = {"id": 296, "name": "Steven", "age_group": "18-20", "gender": "Male", "field_of_study": "Engineering & Built Environment", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 1}
Cheng = {"id": 297, "name": "Cheng", "age_group": "24-26", "gender": "Male", "field_of_study": "Medical, Dental, Health & Pharmacy", "income_range": "No income", "greed_scale": 0, "fear_scale": 1}
Kate = {"id": 298, "name": "Kate", "age_group": "24-26", "gender": "Female", "field_of_study": "Business & Management", "income_range": "At least RM1700", "greed_scale": 4, "fear_scale": 5}
Stephen = {"id": 299, "name": "Stephen", "age_group": "18-20", "gender": "Prefer not to say", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 1, "fear_scale": 1}
Nadia = {"id": 300, "name": "Nadia", "age_group": "18-20", "gender": "Female", "field_of_study": "Business & Management", "income_range": "No income", "greed_scale": 3, "fear_scale": 3}

personas = [
    Sofia, Dylan, Ana, Kim, Julia, Jeremy, Eva, Dennis, Aiden, Connor,
    Rohan, Anita, Angela, Daniel, Javier, John, Victoria, Andre, Iris, Ivan,
    Ximena, Rina, Jay, Serena, Lara, Adrian, Gemma, Vikram, Michelle, Gina,
    Gabriel, Jason, Mia, Yvonne, Sasha, Omar, Darren, Natalie, Mila, Keith,
    Ava, Sophie, Elijah, Olivia, Chris, Lina, Neha, Isaac, Carlos, Ayaan,
    Jin, Liam, Xavier, Pierre, Deepa, Irene, Zane, Vincent, Maria, Richard,
    Ian, Claire, Ibrahim, Heidi, Derek, Melissa, Eric, Mohamed, Summer, Celine,
    Martin, Anthony, Luis, Travis, Colin, Kelly, Neil, Eli, Tina, Joel,
    Valerie, Erin, Marina, Yuki, Bryce, Dina, Miguel, Grace, Robert, Owen,
    Pamela, Andrew, Edward, Rebecca, Alicia, Rachel, Gavin, Ivy, Teresa, Ursula,
    Diana, Layla, Yusuf, Tracy, Ravi, Matteo, June, Lena, Mark, Joanna,
    Carmen, Emma, Vivian, Yan, Noah, Laura, Ken, Ruby, Nora, Lily,
    Jasmine, Oscar, Ricardo, Hui, Samir, Paige, Kamal, Julian, Violet, Devi,
    Brandon, Chloe, Maya, Victor, Susan, Jane, Logan, Dana, Wei, Harvey,
    Michael, Vera, Yi, Elisa, Kyle, Adam, Brian, Xin, Reza, Haruto,
    Tasha, Farid, Rafael, Scott, Tyler, Aaron, Nurul, Justin, Daisy, Kai,
    Blake, Felix, William, David, Mira, Imran, Shanice, Kevin, Qian, Lucy,
    George, Boris, Aisha, Maddie, Shawn, Francis, Elena, Rose, Kavya, Aria,
    Ashley, Joshua, Anna, Sara, Mei, Marcus, Theo, Zoe, Jose, Grant,
    Elaine, Ethan, Leo, Cameron, Lucas, Lydia, Fiona, Quinn, Nicole, Selena,
    Ines, Tom, Hassan, Ben, Henry, Raj, Vanessa, Hana, Sam, Zain,
    Wendy, Emily, Emil, Tariq, Bryan, Siti, Sabrina, Yara, Peter, Mabel,
    Shane, Sean, Tiffany, Timothy, Cora, Amelia, Jocelyn, Alice, Jamie, Samantha,
    Stella, Clara, Jonah, Ella, Brianna, Nathan, Sharon, Anya, Zul, Jordan,
    Matthew, Lauren, Uma, Zara, Bella, Molly, Mason, Kayla, Evan, Yasmin,
    Karen, Bianca, Elliot, Diego, Damian, Freya, Tara, Zahra, Joseph, Alex,
    Marcel, James, Isabel, Paul, Leah, Nina, Ryan, Thomas, Carla, Hannah,
    Philip, Eileen, Amy, Priya, Naomi, Willow, Kenji, Luke, Linda, Abigail,
    Rahul, Patrick, Rosa, Nicholas, Jade, Orla, Kiara, Alan, Nadine, Jack,
    Farah, Megan, Faith, Min, Jia, Steven, Cheng, Kate, Stephen, Nadia,
]

# ===== Public Goods Game =====

SEED, ENDOWMENT, ROUNDS, SIZE = 42, 10, 10, 5

def decide(p, others):
    """Tokens (0-10) a persona contributes; others is None in round 1."""
    g, f = p["greed_scale"], p["fear_scale"]
    if g >= 4:                                   # free rider
        return 0
    if others is None:                           # round 1: expectation of others
        expected = ENDOWMENT - f
    else:                                        # later: fear shifts weight to the lowest giver
        average, lowest = sum(others) / len(others), min(others)
        expected = (1 - f / 10) * average + (f / 10) * lowest
    c = (1 - g / 10) * expected                  # imperfect conditional cooperator
    return max(0, min(ENDOWMENT, int(c + 0.5 + 1e-9)))


order = personas[:]
random.Random(SEED).shuffle(order)
groups = [order[i:i + SIZE] for i in range(0, len(order), SIZE)]

results = []
for gid, members in enumerate(groups, 1):          # same group for all rounds
    previous, cumulative = None, [0.0] * SIZE
    for rnd in range(1, ROUNDS + 1):
        c = [decide(p, None if previous is None else previous[:i] + previous[i + 1:])
             for i, p in enumerate(members)]
        total = sum(c)
        for i, p in enumerate(members):
            payoff = (ENDOWMENT - c[i]) + total * 2 / 5
            cumulative[i] += payoff
            results.append({"round": rnd, "group": gid, **p, "endowment": ENDOWMENT,
                            "contribution": c[i], "kept": ENDOWMENT - c[i],
                            "group_total_contribution": total, "payoff": round(payoff, 1),
                            "cumulative_payoff": round(cumulative[i], 1)})
        previous = c

summary = []
for p in personas:
    r = [x for x in results if x["id"] == p["id"]]
    summary.append({**p, "group": r[0]["group"],
                    "avg_contribution": round(sum(x["contribution"] for x in r) / ROUNDS, 2),
                    "total_payoff": r[-1]["cumulative_payoff"]})

report = []          # the same tables, kept for the extra Excel sheet
def mean(v): return sum(v) / len(v)
def table(title, label, keys, rows_for, value_key, payoff_title, payoff_key):
    report.append(("title", [title]))
    report.append(("header", [label, "Avg Contribution", payoff_title]))
    print(f"\n{title}")
    print("-" * 58)
    print(f"{label:<12}{'Avg Contribution':>20}{payoff_title:>26}")
    print("-" * 58)
    for k in keys:
        r = rows_for(k)
        print(f"{k:<12}{mean([x[value_key] for x in r]):>20.2f}{mean([x[payoff_key] for x in r]):>26.2f}")
        report.append(("row", [k, round(mean([x[value_key] for x in r]), 2), round(mean([x[payoff_key] for x in r]), 2)]))
    print("-" * 58)
    report.append(("blank", []))

table("RESULTS BY ROUND (all 60 groups)", "Round", range(1, ROUNDS + 1),
      lambda n: [x for x in results if x["round"] == n],
      "contribution", "Avg Payoff per Round", "payoff")

report.append(("title", ["OVERALL RESULTS (all groups, all rounds)"]))
report.append(("row", ["Average contribution (tokens)", round(mean([x["contribution"] for x in results]), 2)]))
report.append(("row", ["Average payoff per round (tokens)", round(mean([x["payoff"] for x in results]), 2)]))
report.append(("blank", []))
print("\nOVERALL RESULTS (all groups, all rounds)")
print("-" * 58)
print(f"Average contribution     : {mean([x['contribution'] for x in results]):.2f} tokens")
print(f"Average payoff per round : {mean([x['payoff'] for x in results]):.2f} tokens")
print("-" * 58)

for title, key in (("RESULTS BY GREED SCALE", "greed_scale"), ("RESULTS BY FEAR SCALE", "fear_scale")):
    table(title, "Scale", range(6),
          lambda s: [x for x in summary if x[key] == s],
          "avg_contribution", "Avg Total Payoff (10 rds)", "total_payoff")

# checks
for x in results:
    assert abs(x["payoff"] - (10 - x["contribution"] + x["group_total_contribution"] * 2 / 5)) < 1e-6
    assert 0 <= x["contribution"] <= 10


# ===== Save everything in ONE Excel file with 3 sheets =====
def write_report(wb, report, title="results_tables"):
    """Put the printed result tables into one extra sheet."""
    ws = wb.create_sheet(title)
    for kind, values in report:
        ws.append(values)
        if kind in ("title", "header"):
            for cell in ws[ws.max_row]:
                cell.font = Font(bold=True)
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 28


def save_workbook(filename, sheets):
    wb = Workbook()
    wb.remove(wb.active)
    for title, rows in sheets.items():
        ws = wb.create_sheet(title)
        headers = list(rows[0].keys())
        ws.append(headers)
        for row in rows:
            ws.append([row[h] for h in headers])
        for cell in ws[1]:
            cell.font = Font(bold=True)
        ws.freeze_panes = "A2"
        for i, h in enumerate(headers, 1):
            width = max(len(str(h)), *(len(str(r[h])) for r in rows)) + 2
            ws.column_dimensions[get_column_letter(i)].width = min(width, 40)
    write_report(wb, report)
    wb.save(filename)

save_workbook("ai_agents_pgg.xlsx", {
    "population": personas,
    "pgg_results": results,
    "pgg_summary": summary,
})
print("\nSaved ai_agents_pgg.xlsx (sheets: population, pgg_results, pgg_summary, results_tables)")