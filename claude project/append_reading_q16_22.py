#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""將閱讀測驗題目 Q16–22 附加至 exam_output_v3.docx（含兩版 Q17，Q20 待補）"""

import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from docx import Document
import fmt

OUTPUT_FILE = "exam_output_v3.docx"

QUESTIONS = [
    {
        "num": 16,
        "text": "Which of the following is TRUE about Miami in the reading?",
        "options": {
            "A": "In South Beach, you can enjoy delicious Cuban food and hear Spanish everywhere.",
            "B": "Because Miami is very cold and dry in summer, people like to stay in the water.",
            "C": "You can see many special and colorful buildings from the 1930s in Little Havana.",
            "D": "Miami is a great place to experience Latin American culture and see wild animals.",
        },
    },
    {
        "num": 17,
        "text": "What can we learn from the story of Pandora's Box?",
        "options": {
            "A": "We should always follow the rules and never ask questions.",
            "B": "Even when bad things happen, hope can help us move on.",
            "C": "Gods are always wise and never make mistakes.",
            "D": "Opening a gift box is always dangerous.",
        },
    },
    {
        "num": 17,
        "text": 'In the reading, the writer says Miami\'s summer air "feels hot and wet." What does this tell us about the weather?',
        "options": {
            "A": "The weather brings many sudden rain showers to the city every day.",
            "B": "The heavy and warm air makes people want to stay in the water to cool down.",
            "C": "The alligators in the Everglades make the land wet and very dangerous.",
            "D": "People need to drink hot water and wear heavy jackets at the beach.",
        },
    },
    {
        "num": 18,
        "text": "Which of the following is TRUE about drones?",
        "options": {
            "A": "In the beginning, farmers used drones to watch enemy areas from the sky.",
            "B": "GPS helps the pilot on the ground know their own location, not the drone's.",
            "C": "A drone can use GPS to fly, complete a task, and return home without help.",
            "D": "Many countries regulate pilots, but they never make rules about drones themselves.",
        },
    },
    {
        "num": 19,
        "text": 'In the reading, the writer says drones can find lost people "faster than a large team of people on foot." What does "on foot" mean here?',
        "options": {
            "A": "Walking and searching on the ground without using any machines.",
            "B": "A rescue team wearing special shoes to walk in mountains and forests.",
            "C": "A group of people standing on one foot to look for someone lost.",
            "D": "People using their feet to kick away trees and rocks while searching.",
        },
    },
    {
        "num": 21,
        "text": "Which of the following is TRUE about Shakespeare?",
        "options": {
            "A": "Poor people came to the Globe to watch plays, but rich people never went there.",
            "B": "Shakespeare became famous mainly because he grew up in a beautiful small town.",
            "C": "The actors in his plays depended on lights and sound effects to perform well.",
            "D": "Shakespeare wrote plays with both sad and funny stories for people of all backgrounds.",
        },
    },
    {
        "num": 22,
        "text": 'The Globe theater is planning to show a "tragedy" this weekend. According to the reading, which play should they choose?',
        "options": {
            "A": "A play about a magic forest where animals can talk and sing happily.",
            "B": "A play about a poor boy who finds lots of money and becomes a king.",
            "C": "A play about a brave soldier who loses his life in a terrible war.",
            "D": "A play about two young students who play a funny joke on their teacher.",
        },
    },
]

doc = Document(OUTPUT_FILE)

for q in QUESTIONS:
    fmt.write_question(doc, q["num"], q["text"], q["options"])

doc.save(OUTPUT_FILE)
print(f"OK Q16–22（含兩版Q17，跳Q20）已附加至 {OUTPUT_FILE}")
