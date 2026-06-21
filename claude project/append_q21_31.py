#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將閱讀測驗題目 Q21–25, Q27–31 附加至 exam_output_v3.docx"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

QUESTIONS = [
    {
        "num": 21,
        "text": "According to the graph and the reading, which of the following is TRUE?",
        "options": {
            "A": "Moon Lake is the least popular (最不受歡迎的) place in Star City in the spring.",
            "B": "More people visited Moon Lake than Galaxy Museum in the fall.",
            "C": "Over 90,000 tourists enjoyed riding roller coasters at Galaxy Museum in the winter.",
            "D": "Starlight Theme Park always has the highest number of tourists all year round.",
        },
    },
    {
        "num": 22,
        "text": "Why does Starlight Theme Park have the lowest number of visitors in the winter?",
        "options": {
            "A": "Because the city government gives away free tickets to the Galaxy Museum.",
            "B": "Because people want to see the beautiful red leaves at Moon Lake instead.",
            "C": "Because it is a great time to stay indoors and look at the stars in the sky.",
            "D": "Because the freezing weather makes it a bad time to enjoy the outdoor roller coasters.",
        },
    },
    {
        "num": 23,
        "text": "What can we learn about Leo and Mia from the conversation?",
        "options": {
            "A": "They are comparing different tourist spots to write a school report.",
            "B": "They are planning to travel to Star City and Moon Lake next week.",
            "C": "They both think Starlight Theme Park is the only fun place to visit.",
            "D": "They must ask the city government for the graph to finish their homework.",
        },
    },
    {
        "num": 24,
        "text": "Which of the following is TRUE about people's clothing choices in the reading?",
        "options": {
            "A": "Men in the past usually wore shorts and slippers when they went out.",
            "B": "People wear casual clothes today, so they don't care about their styles at all.",
            "C": "Some people choose small crossbody bags because they can put many things inside.",
            "D": "The bags people carry can show their personal styles to the world.",
        },
    },
    {
        "num": 25,
        "text": "What might be the best title for this reading?",
        "options": {
            "A": "How to Make Your Own Crossbody Bags",
            "B": "Why Do People Sleep in Their Pajamas?",
            "C": "Fashion Changes, but Style Is Your Own",
            "D": "The History of Nice Shirts and Big Purses",
        },
    },
    {
        "num": 27,
        "text": 'In the third paragraph, the author says "ichirei is not just a gesture — a movement of the body — but a way of thinking." What does the author mean?',
        "options": {
            "A": "Japanese children must spend a lot of time thinking about how to move their heads.",
            "B": "A good bow is a good physical exercise for students to play sports well at school.",
            "C": "Bowing helps young people learn to respect others and be polite from the heart.",
            "D": "Players only need to bow to their coaches when they win the game and feel happy.",
        },
    },
    {
        "num": 28,
        "text": "Which of the following is TRUE about the story in the reading?",
        "options": {
            "A": "Doc Brown uses the machine to travel back to 1955 and help Marty.",
            "B": "Marty travels back to 1955 because he wants to change his parents' love story.",
            "C": "Marty uses the lightning strike to send the machine forward to 2015, not back to 1985.",
            "D": "Marty's actions in the past change his dad into a strong and brave man in 1985.",
        },
    },
    {
        "num": 29,
        "text": 'In the reading, Marty "feels completely lost" in 1955. What does "feel lost" mean here?',
        "options": {
            "A": "He cannot find the right map to his house in 1955.",
            "B": "He does not know what to do.",
            "C": "He loses his wallet and spends all his money in town.",
            "D": "He misses his family and cries on the street all day long.",
        },
    },
    {
        "num": 30,
        "text": "Which of the following is TRUE about Yingge in the reading?",
        "options": {
            "A": "The local artisans spend years learning because the hot kiln often breaks the pots.",
            "B": "In the workshops, the clay spins and slides everywhere to make the finished bowls stronger.",
            "C": "You can find two-hundred-year-old pots and vases in every shop on Yingge Old Street.",
            "D": "Visitors can buy hand-made ceramics and experience the making of pottery in this town.",
        },
    },
    {
        "num": 31,
        "text": 'In the reading, the writer says the clay "spins and slides everywhere" at first. What does this tell us about making pottery?',
        "options": {
            "A": "You must spin the pottery wheel very fast to make the clay hard and strong.",
            "B": "It is not easy for a beginner to keep the clay in the right place and shape it.",
            "C": "The visitors often slide and fall down because the floor of the workshop is wet.",
            "D": "The local artisans can shape the clay into a beautiful teapot in just a few seconds.",
        },
    },
]

doc = Document(OUTPUT_FILE)

for q in QUESTIONS:
    fmt.write_question(doc, q["num"], q["text"], q["options"])

doc.save(OUTPUT_FILE)
print(f"OK Q21-25, Q27-31 已附加至 {OUTPUT_FILE}")
