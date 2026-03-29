#----------------------------------------
#scrape film data and add to sql database
#----------------------------------------

from bs4 import BeautifulSoup
import requests
import time
import re
from openpyxl import Workbook

def time_to_minutes(time_str):
    hours = re.search(r'(\d+)h', time_str)
    minutes = re.search(r'(\d+)m', time_str)
    
    h = int(hours.group(1)) if hours else 0
    m = int(minutes.group(1)) if minutes else 0
    
    return h * 60 + m



main_url = "https://www.themoviedb.org/movie?page="
wb = Workbook()
ws = wb.active
ws.title = "films"
header = ["", "Title", "Genres", "Directors", "Screenwriters", "Runtime", "Langueage"]
ws.append(header)

count = 1
for i in range(1):
    print(f"Page {i+1}:")
    main_result = requests.get(main_url + str(i+1))
    main_doc = BeautifulSoup(main_result.text, "html.parser")

    urls = main_doc.select("h2 a")
    urls = ["https://www.themoviedb.org/" + u.get("href") for u in urls]

    for url in urls:
        result = requests.get(url)
        doc = BeautifulSoup(result.text, "html.parser")

        #find title
        title = doc.select_one("h2 a").text

        #find genres
        genres = doc.select("span.genres a")
        genres = [g.text.strip() for g in genres]

        #find directors
        people = doc.select("ol.people li.profile")
        people = [p.text.strip().replace("\n", " | ") for p in people]

        #find runtime
        runtime = doc.select_one("span.runtime")
        runtime = runtime.text.strip()
        runtime = time_to_minutes(runtime)

        #find language
        language = doc.select("section.facts.left_column p strong bdi")
        language = language[1].parent.parent.text.strip()[18:]

        #add to xlsx
        new_row = [count, title, genres[0], people[0], people[0], runtime, language]
        ws.append(new_row)
        count = count + 1
        print(title)
        print(runtime)
        print(genres)
        print(people)
        print(language)
        print("\n")

        time.sleep(0.5)

wb.save(filename="films.xlsx")