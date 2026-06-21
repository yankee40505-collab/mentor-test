#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""明道國中完整段考 Word 排版工具
執行：python full_exam_formatter.py
產出：full_exam_output.docx
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUTPUT_FILE = "full_exam_output.docx"

# ── 縮排 / Tab 設定 ────────────────────────────────────────────────────
# HANG：題號「16. (      )　」整體寬度，約 3.0 cm；換行文字對齊此處
HANG         = Cm(3.0)
# OPT_HANG：選項「(A) 」寬度，換行對齊選項文字
OPT_HANG     = Cm(0.85)
# 文意字彙：提示欄位寬度
VOCAB_TAB_CM = 5.5
VOCAB_TAB    = Cm(VOCAB_TAB_CM)

# 4 選項一行的 tab 止（從版面左邊界算起，單位 cm）
# 版面寬 = 21 - 2.5 - 2.5 = 16 cm；選項起點在 HANG=3.0；每欄 ≈ 3.25 cm
OPT4_TABS = (6.3, 9.6, 12.9)
# 2 選項一行的 tab 止（在 16 cm 中對分，選項起點 3.0，二等分 ≈ 9.5）
OPT2_TAB  = 9.5

# ══════════════════════════════════════════════════════════════════════
# 考卷資料
# ══════════════════════════════════════════════════════════════════════

HEADER = {
    "title":  "明道國中二年級英語段考",
    "fields": "班級：______　姓名：____________　座號：___　成績：______",
    "instr":  "★ 本試卷共四大題，請仔細閱讀題目後作答。",
    "footer": "明道國中 114 學年度第二學期 國二英文科 段考",
}

SEC1 = {
    "roman": "一", "title": "文法選擇題", "note": "每題 2 分，共 30 分",
    "instr": "請選出最適合填入空格的選項，或選出正確／錯誤的句子。",
    "qs": [
        {"t": "下列哪一句文法完全正確？", "o": [
            "Although she was tired, but she still finished all her homework.",
            "Both of the students have a headache, aren't they?",
            "Neither of my parents is coming to the school event tonight.",
            "Many of the information on the Internet are not true."]},
        {"t": "下列哪一句文法完全正確？", "o": [
            "I am stronger than all my classmates, am I?",
            "There is no reason for being rude, is there?",
            "Let's take a break and go for a walk, will we?",
            "She seldom talks in class, isn't she?"]},
        {"t": "下列哪一句文法完全正確？", "o": [
            "One of my brother is a great cook.",
            "Do you feel like to try the new dessert shop after school?",
            "Although none of them wanted to go, they still had to.",
            "Most of the homeworks are already done."]},
        {"t": "If you want to ______ up your smartphone, you need to plug it in first. It has no battery left.", "o": [
            "wake", "power", "treat", "turn"]},
        {"t": "Mom bought a lot of honey and a dozen lemons for my sore throat. Much of the honey ______ used to make the hot drink, and most of the lemons ______ eaten by my sister.", "o": [
            "was ; were", "were ; was", "was ; was", "were ; were"]},
        {"t": "A: Which of the two doctors are you going to visit for your headache?\nB: ______ of them ______ available today. I can't see ______ of them until tomorrow.", "o": [
            "Neither ; is ; either", "Both ; are ; neither", "None ; is ; any", "Neither ; are ; both"]},
        {"t": "______ Emily had a terrible stomachache, she didn't ______ going to the hospital and only rested at home.", "o": [
            "Although ; want", "Though ; feel like", "Because ; feel like", "Although ; would like"]},
        {"t": "There are three nurses in the hospital. ______ of them ______ great care of the patients, but the other one just stands there doing nothing. That means ______ of them are helpful.", "o": [
            "Two ; take ; not all", "Both ; takes ; neither", "Some ; takes ; not both", "All ; take ; none"]},
        {"t": "After reading the article, I believe that both of the athletes ______ great role models for young people, ______?", "o": [
            "are ; don't I", "is ; isn't it", "are ; aren't they", "is ; aren't they"]},
        {"t": "One of my classmates is never late for school, ______?", "o": [
            "isn't she", "is she", "aren't they", "are they"]},
        {"t": "______ Tom failed the first test, he kept studying hard and got an excellent grade in the end.", "o": [
            "Although, but", "So", "Although", "Because"]},
        {"t": "I ______ Kevin is a good fit for the role. He doesn't have enough experience.", "o": [
            "think not", "not think", "don't think", "thinking not"]},
        {"t": "Let's make sure all of the milk ______ fresh before we use it, ______?", "o": [
            "are ; will we", "is ; shall we", "are ; shall we", "is ; will we"]},
        {"t": "______ of the information about the new medicine ______ true, ______? Don't believe everything you read on the Internet.", "o": [
            "Few ; is ; isn't it", "Little ; is ; is it", "Few ; are ; are they", "Little ; are ; aren't they"]},
        {"t": "Every one of the players on the school team ______ to join the game, but ______ of them are allowed to play because they caught a bad cold.", "o": [
            "want ; little", "wants ; few", "want ; few", "wants ; little"]},
    ]
}

SEC2 = {
    "roman": "二", "title": "閱讀測驗", "note": "每題 2 分",
    "passages": [
        {
            "q_start": 16, "q_end": 18,
            "instr": "請閱讀以下短文，選出最適合的答案。",
            "body": [
                "Octopuses are some of the smartest animals in the ocean. Because they have no bones in their bodies, they can squeeze through very small holes. For example, a large octopus can push its whole body through a hole that is as small as a coin. This special ability makes them excellent at running away from dangerous animals that want to catch them.",
                "Octopuses are also famous for being great escape artists. In many aquariums around the world, workers often find octopuses outside their tanks in the morning. So how do they do it? When the lights go out at night, an octopus can use its strong arms to open the top of its tank. It may then crawl across the floor, visit another tank, eat some fish, and quietly go back home before the sun comes up. Some octopuses can even shoot water at light bulbs to turn off the lights by themselves. This shows how clever they really are.",
                "Besides escaping, octopuses are also masters of hiding. When a shark or a dolphin comes near, an octopus can change the color of its skin in just one second. It can look exactly like a rock or a piece of the ocean floor. If the dangerous animal still finds it, the octopus will shoot a cloud of dark ink into the water. The ink hurts the animal's eyes and nose, and this gives the octopus just enough time to swim away safely.",
                "Because octopuses have so many survival skills and are so good at thinking, scientists love to study them. They show us that the ability to think and solve problems does not only belong to humans or dogs. The ocean is truly full of surprises.",
            ],
            "vocab": ["aquarium (n.) 水族館", "squeeze (v.) 擠入"],
            "qs": [
                {"t": "What can we infer from the passage about octopuses?", "o": [
                    "They only use dark ink to protect themselves from danger.",
                    "They are not as smart as scientists once believed.",
                    "They have more than one way to stay safe from danger.",
                    "They can only survive in aquariums, not in the wild ocean."]},
                {"t": "According to the passage, what does an octopus do when it escapes from its tank at night?", "o": [
                    "It changes its skin color to look like the floor and hides there until morning.",
                    "It opens the tank, visits another tank to eat fish, and returns before sunrise.",
                    "It shoots ink at the workers and then crawls to a safer place in the building.",
                    "It breaks the light bulbs and then swims through a small hole to leave the building."]},
                {"t": "In the third paragraph, what does \"this\" refer to in \"...and this gives the octopus just enough time to swim away safely\"?", "o": [
                    "The octopus changing the color of its skin",
                    "The dangerous animal finding the octopus on the ocean floor",
                    "The octopus shooting dark ink into the water",
                    "The rock or piece of the ocean floor that the octopus hides behind"]},
            ]
        },
        {
            "q_start": 19, "q_end": 20,
            "instr": "請閱讀以下短文，選出最適合的答案。",
            "body": [
                "Once upon a time, there was a man who felt very angry with his friend. Instead of hiding his feelings, he went to talk to his friend directly and told him everything. Because they both shared their true feelings with each other, the man's anger quickly went away, and they became good friends again.",
                "A few weeks later, the man felt very angry with his enemy — someone he hated very much. But this time, he decided to say nothing. He kept his anger deep inside his heart. Day and night, he watered his anger with his fears and tears. Whenever he saw this person on the street, he put on a bright smile, but those smiles were not real at all. Slowly, the dark feelings grew into a terrible tree inside his mind. The tree became bigger and bigger as the days went by.",
                "One day, the tree grew a beautiful and bright apple. The man's enemy saw the apple shining in the garden and wanted it very badly. When night came and it was completely dark outside, the enemy walked quietly into the garden and ate the apple. The next morning, the man felt happy when he saw his enemy lying still under the tree. The apple was full of poison, and the enemy died.",
                "However, the story did not end well for the man, either. Although his enemy was gone, the anger that he kept inside for so long turned his own heart into a dark and cold place. This old story teaches us something important: when we hide our anger and let it grow, we may hurt not only others but also ourselves.",
            ],
            "vocab": ["poison (n.) 毒藥"],
            "qs": [
                {"t": "According to the article, why did the man's anger quickly go away after fighting with his friend?", "o": [
                    "His friend said sorry to him right away.",
                    "The man decided to forget about his feelings.",
                    "They both talked about their true feelings with each other.",
                    "The man's friend gave him a beautiful gift."]},
                {"t": "What can we learn from this story?", "o": [
                    "We should always be kind to our enemies so they will not hurt us.",
                    "Hiding our anger for a long time can cause harm to both others and ourselves.",
                    "People who share their feelings with friends will never feel angry again.",
                    "It is best to keep our feelings inside our heart so we can stay calm."]},
            ]
        },
        {
            "q_start": 21, "q_end": 23,
            "instr": "請閱讀以下短文，選出最適合的答案。",
            "body": [
                "In 1547, in the busy city of London, two boys were born on the same day. Their lives, however, were very different. Tom Canty was a poor boy who lived in a dirty, crowded neighborhood. He was often hungry and treated badly. Prince Edward, on the other hand, lived in a large palace and had everything he needed.",
                "One afternoon, Tom walked to the palace gates because he wanted to see the Prince. When the guards pushed him away, Prince Edward stepped in and invited him inside. The two boys soon found that they looked exactly alike. Excited by this discovery, they decided to swap clothes for fun. The plan did not go well. The guards saw the Prince's clothes on Tom and threw the real Prince out, believing he was just a poor boy. Inside the palace, Tom had to act like a prince, but he struggled with all the difficult rules of royal life.",
                "This story is from Mark Twain's The Prince and the Pauper. It is not only a story about two boys who switch places. It also teaches an important lesson about understanding others. Edward experienced the hunger, cold, and unfair treatment that poor people faced every day. Tom, on the other hand, learned that being a prince was not easy because it came with many heavy duties and little freedom. Through this adventure, both boys saw the world through new eyes. They realized that no matter what clothes a person wears, everyone feels fear, joy, and the need for kindness.",
            ],
            "vocab": ["pauper (n.) 窮人", "swap (v.) 交換", "duty (n.) 責任；義務"],
            "qs": [
                {"t": "What is the main idea of this article?", "o": [
                    "A prince decided to leave the palace and live as a poor boy forever.",
                    "Two boys who looked alike changed places and learned to understand each other's life.",
                    "Mark Twain wrote a story to show that poor people should work harder to change their lives.",
                    "Tom Canty tricked Prince Edward and took over the palace."]},
                {"t": "What can we learn from Edward's experience after he left the palace?", "o": [
                    "Edward decided to give all the palace's food to poor people right away.",
                    "Edward understood for the first time what it felt like to be poor and treated unfairly.",
                    "Edward always knew that poor people's lives were very hard before the swap.",
                    "Edward enjoyed living outside the palace because he had more freedom there."]},
                {"t": "In the third paragraph, what does \"it\" refer to in \"it also teaches an important lesson\"?", "o": [
                    "The city of London",
                    "The Prince and the Pauper",
                    "The swap of clothes",
                    "The life inside the palace"]},
            ]
        },
        {
            "q_start": 24, "q_end": 26,
            "instr": "請閱讀以下短文，選出最適合的答案。",
            "body": [
                "Imagine a bird that never touches the ground for months at a time. This is not a dream — it is the real life of the common swift. These small, dark birds are some of the most impressive animals in the world. While most birds need to land on branches to rest, swifts are built for a life entirely in the air.",
                "Scientists have found that swifts spend almost their whole lives flying. When they travel to warmer places in winter, they can stay in the air for up to ten months without landing. They catch insects, drink water, and even sleep while flying! To sleep in the air, swifts use a special way: one half of the brain rests while the other half stays awake to keep them on the right path.",
                "Why do they choose such a difficult life? The answer is safety and food. By staying in the sky, they can avoid many dangerous animals on the ground, such as snakes and cats. Also, the upper sky is full of tiny insects that the wind carries, so swifts always have something to eat.",
                "The swift's wings are long and curved, which helps them glide smoothly and save energy. Their legs, however, are very short and weak, so it is almost impossible for them to take off from the ground. Because of this, they spend most of their lives in the sky. They only land when they need to take care of their babies in their nests. The amazing life of the swift shows us that nature is full of wonders, and that some animals have truly found a special way to survive.",
            ],
            "vocab": ["swift (n.) 雨燕", "glide (v.) 滑翔", "survive (v.) 生存；存活"],
            "qs": [
                {"t": "What is the main idea of this article?", "o": [
                    "Swifts are the fastest birds in the world and can fly higher than any other animal.",
                    "Swifts have a unique way of living because they spend almost all of their lives in the air.",
                    "Scientists are worried about swifts because their legs are too weak to walk on the ground.",
                    "Swifts and other birds both sleep in trees, but swifts can also sleep while flying."]},
                {"t": "According to the article, what can we learn about the common swift?", "o": [
                    "It uses both halves of its brain to rest at the same time while it is flying.",
                    "It cannot survive without landing on the ground at least once every month.",
                    "It lands only when it needs to raise its young, and spends the rest of its life in the sky.",
                    "It builds its nest high in the sky so that no animals on the ground can find it."]},
                {"t": "Why are swifts' weak legs mentioned in the article?", "o": [
                    "To show that swifts are not as strong as other birds.",
                    "To explain why swifts must spend most of their lives flying.",
                    "To show that swifts cannot find food on the ground.",
                    "To explain how swifts can sleep while flying."]},
            ]
        },
        {
            "q_start": 27, "q_end": 29,
            "instr": "請閱讀以下短文，選出最適合的答案。",
            "body": [
                "In the world of pop music, success often looks easy. However, behind every hit song and big concert, there is usually a long story of hard work and struggle. EJAE is a talented singer, songwriter, and music producer who became well-known because she never stopped trying, even when things were very hard.",
                "When EJAE was young, she had a big dream of making music. In the early years of her career, she heard \"no\" many times from music companies and agents. Many people told her that her style was not popular enough or that she did not fit what the industry wanted. Instead of giving up, EJAE treated those rejections as important lessons. She believed that if no one would open a door for her, she would build her own.",
                "She then decided to focus on what she loved most: writing songs. She moved to South Korea, where she learned about a new culture and the ways of the K-pop music industry. Living in a new place was not easy, but she worked hard every day. Her hard work paid off. She started writing and producing songs for some of the biggest names in music, and her work touched millions of listeners around the world.",
                "Today, EJAE is not only a songwriter for others but also an artist in her own right. Her story teaches us that \"overnight success\" is not often the truth. Behind a person's success, there are usually thousands of hours of hard work and the courage to keep going when others do not believe in them. Whether you are chasing a dream in music, sports, or school, remember EJAE's story: persistence is the bridge between rejection and success.",
            ],
            "vocab": ["rejection (n.) 拒絕", "persistence (n.) 堅持", "producer (n.) 音樂製作人"],
            "qs": [
                {"t": "What is the main idea of this article?", "o": [
                    "South Korea has the best music industry in the world.",
                    "EJAE is the most famous singer in pop music today.",
                    "Hard work and persistence can help a person succeed, even after many rejections.",
                    "Music companies should give more chances to new singers."]},
                {"t": "What can we learn from the way EJAE dealt with rejections?", "o": [
                    "She stopped trying and looked for a different job.",
                    "She used the \"no's\" she heard as chances to learn and grow.",
                    "She asked music companies to change their rules for her.",
                    "She decided that writing songs was too hard and gave up."]},
                {"t": "According to the article, which of the following is TRUE about EJAE?", "o": [
                    "She grew up in South Korea and learned K-pop there.",
                    "She only writes songs for other singers and is not an artist herself.",
                    "She moved to South Korea to learn about K-pop and wrote songs for famous musicians.",
                    "Music companies said \"yes\" to her ideas at the beginning of her career."]},
            ]
        },
        {
            "q_start": 30, "q_end": 32,
            "instr": "請閱讀以下短文，選出最適合的答案。",
            "body": [
                "Sanrio is a Japanese company that started in 1960. Today, it is known all over the world. You may know Hello Kitty with her red bow, but Sanrio has many other popular characters, too, such as Cinnamoroll, My Melody, and Pompompurin. These cute characters are part of what people call \"Kawaii\" culture — a Japanese word that means cuteness.",
                "What makes Sanrio so special? The answer is its main idea: \"Small Gift, Big Smile.\" Sanrio believes that its products are not just useful things to own. They help people show care and friendship to the ones they love. A pencil case, a notebook, or a soft toy from Sanrio can bring a big smile to someone's face. People of all ages enjoy these products because they make daily life feel a little warmer and happier.",
                "Sanrio also tells stories very well. Each character has its own personality, background, and even a birthday. Because fans know so much about each character, they feel that these characters are like real friends. People do not just buy a product — they feel they are supporting someone who understands them. This personal connection is one big reason why Sanrio stays popular year after year.",
                "Life can be busy and stressful, and Sanrio's cute characters give people a sense of comfort. They remind us that it is okay to enjoy simple and sweet things in life. Whether you are a child or an adult, Sanrio's message is always clear: a little sweetness can make the world a much brighter place. The brand has grown so large because it does not just sell products — it sells happiness.",
            ],
            "vocab": ["Kawaii (adj.) 可愛的（日文）；指日本可愛文化"],
            "qs": [
                {"t": "What is the main idea of this article?", "o": [
                    "Hello Kitty is the most popular character that Sanrio has ever made.",
                    "Sanrio is successful because it helps people feel happy and connected through cute products.",
                    "Sanrio sells useful products like pencil cases and notebooks at low prices.",
                    "Japanese culture is becoming more and more popular around the world."]},
                {"t": "What can we infer about why people keep buying Sanrio products?", "o": [
                    "Sanrio products are cheaper than other brands, so people buy more of them.",
                    "People feel an emotional connection to the characters, so buying the products feels like supporting a friend.",
                    "Sanrio characters all look the same, which makes it easy for people to remember them.",
                    "Adults do not really enjoy Sanrio products, so the brand mainly sells to children."]},
                {"t": "In the third paragraph, what does \"they\" refer to in \"they feel that these characters are like real friends\"?", "o": [
                    "Sanrio characters",
                    "Sanrio products",
                    "fans",
                    "stories"]},
            ]
        },
        {
            "q_start": 33, "q_end": 34,
            "instr": "請閱讀以下短文，選出最適合的答案。",
            "body": [
                "Have you ever seen a whole city full of people wearing bright pink? That is exactly what happens every year in Vilnius, the capital of Lithuania, during the famous Pink Soup Fest. This fun and colorful festival is all about the country's most beloved dish: a cold pink soup called Šaltibarščiai.",
                "So what makes this soup so special? First, it has a very surprising color. The soup is bright pink because it is made with beets, a root vegetable that gives food a strong and beautiful color. The soup is also made with a sour milk drink, fresh cucumbers, and green herbs. Because it is served cold, it is the perfect meal to enjoy on a hot summer day. People usually eat it with hot boiled potatoes on the side, so they can enjoy both a hot and cold taste at the same time. This interesting difference between hot and cold is one of the main reasons why people love this dish so much.",
                "For the people of Lithuania, this soup is more than just food. It is a symbol of national pride. The Pink Soup Fest brings the whole city together to celebrate this tradition. People wear pink clothes, join exciting competitions, and eat bowls of the famous soup all day long. Families and friends come together to share a dish that their grandparents and great-grandparents also loved. Through events like this festival, younger generations can learn about and feel connected to their own culture and history.",
                "Whether you love food or just enjoy learning about different cultures around the world, the Pink Soup Fest is a truly special experience. It shows us that a simple bowl of food can bring people together and fill an entire city with joy and color.",
            ],
            "vocab": ["beet (n.) 甜菜根", "generation (n.) 世代", "pride (n.) 驕傲；自豪"],
            "qs": [
                {"t": "According to the article, which of the following is NOT true about Šaltibarščiai?", "o": [
                    "It is made with a sour milk drink and fresh cucumbers.",
                    "It is usually served with hot boiled potatoes on the side.",
                    "Its bright pink color comes from a root vegetable called beets.",
                    "It is a hot soup that people enjoy during cold winter months."]},
                {"t": "What can we infer from this article?", "o": [
                    "People in Lithuania do not care about their traditional food because they prefer modern dishes.",
                    "The Pink Soup Fest is only for young people who enjoy competitions and wearing costumes.",
                    "Food can play an important role in keeping a culture alive and bringing people together.",
                    "Šaltibarščiai was invented only a few years ago by a famous chef in Vilnius."]},
            ]
        },
    ]
}

SEC3 = {
    "roman": "三", "title": "文意字彙", "note": "每題 2 分，共 20 分",
    "instr": "請依提示字母及語意填入正確的英文單字。",
    "qs": [
        ("（s_________e）", "After eating too much junk food at the night market, Kevin had a bad ____________ and had to go home early."),
        ("（f_____r）",     "Linda felt very hot and tired, so her mom checked her temperature. She had a high ____________ and needed to stay home."),
        ("（a_____w）",     "The teacher does not ____________ students to use phones in class. They must put their phones away before the test begins."),
        ("（p_______y）",   "The sky looks dark and cloudy. It will ____________ rain this afternoon, so you should bring an umbrella."),
        ("（h_____t）",     "Max made a mistake on the test, but he told the teacher the truth. His ____________ answer surprised everyone in the class."),
        ("（t_____t）",     "The doctor said that drinking warm honey and lemon is a great way to ____________ a sore throat at home. It is helpful and tastes good."),
        ("（e_______n）",   "When the teacher asked Jake to ____________ why he was late, he said his bike had a flat tire and he had to walk to school."),
        ("（m_______e）",   "Peter made a big ____________ on the science test. He put the wrong label on the diagram and lost five points."),
        ("（e_____e）",     "Lucy always has an ____________ when she doesn't finish her homework. Today she said she was too tired, but the teacher didn't accept it."),
        ("（e_____t）",     "Sam didn't ____________ to do well on the math test, but he got a high score. He was very surprised by the result."),
    ]
}

SEC4 = {
    "roman": "四", "title": "整句翻譯", "note": "每題 4 分，共 20 分",
    "instr": "請將下列中文翻譯成正確的英文句子，注意文法與拼字。",
    "qs": [
        "今天天氣很熱，我很想去游泳。",
        "雖然雞蛋看起來很普通，它們其實可以幫助我們更好地集中注意力和記憶事物。",
        "你沒有任何理由讓刻板印象阻礙你。",
        "我的兩個哥哥都非常擅長烹飪，他們把食物當作一種藝術。",
        "你沒有理由在考試中作弊，不是嗎？你一直都很努力。",
    ]
}

ANSWERS = {
    "mc": [
        (1,"C"),(2,"B"),(3,"C"),(4,"D"),(5,"A"),
        (6,"A"),(7,"B"),(8,"A"),(9,"C"),(10,"B"),
        (11,"C"),(12,"C"),(13,"B"),(14,"B"),(15,"B"),
        (16,"C"),(17,"B"),(18,"C"),(19,"C"),(20,"B"),
        (21,"B"),(22,"B"),(23,"B"),(24,"B"),(25,"C"),
        (26,"B"),(27,"C"),(28,"B"),(29,"C"),(30,"B"),
        (31,"B"),(32,"C"),(33,"D"),(34,"C"),
    ],
    "vocab": [
        (35,"stomachache"),(36,"fever"),(37,"allow"),
        (38,"probably"),(39,"honest"),(40,"treat"),
        (41,"explain"),(42,"mistake"),(43,"excuse"),(44,"expect"),
    ],
    "trans": [
        (45, "It's very hot today, and I feel like going swimming."),
        (46, "Although eggs may look common, they can actually help us focus and remember things better."),
        (47, "There is no excuse for you to let stereotypes hold you back."),
        (48, "Both of my brothers are very good at cooking. They use food as a kind of art."),
        (49, "There is no excuse for you to cheat on the test, is there? You always work hard."),
    ]
}


# ══════════════════════════════════════════════════════════════════════
# 工具函式
# ══════════════════════════════════════════════════════════════════════

def ar(para, text, bold=False, size=11, color=None):
    """Add a run: Times New Roman (ASCII) + 標楷體 (CJK)."""
    run = para.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = 'Times New Roman'
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), '標楷體')
    if color:
        run.font.color.rgb = RGBColor(*color)
    return run


def add_tab_stops(para, *positions_cm):
    """Left-aligned tab stops at given cm positions from left margin."""
    pPr = para._p.get_or_add_pPr()
    tabs_el = pPr.find(qn('w:tabs'))
    if tabs_el is None:
        tabs_el = OxmlElement('w:tabs')
        pPr.append(tabs_el)
    for pos in positions_cm:
        tab = OxmlElement('w:tab')
        tab.set(qn('w:val'), 'left')
        tab.set(qn('w:pos'), str(int(pos * 567)))
        tabs_el.append(tab)


def add_field(paragraph, field_name, size=9):
    """Insert a Word field (PAGE or NUMPAGES) into a paragraph run."""
    run = paragraph.add_run()
    run.font.size = Pt(size)
    run.font.name = 'Times New Roman'
    fldChar_begin = OxmlElement('w:fldChar')
    fldChar_begin.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = f' {field_name} '
    fldChar_end = OxmlElement('w:fldChar')
    fldChar_end.set(qn('w:fldCharType'), 'end')
    run._r.append(fldChar_begin)
    run._r.append(instrText)
    run._r.append(fldChar_end)


def setup_footer(doc):
    """Add two-line footer: exam title + page/total pages."""
    for section in doc.sections:
        footer = section.footer
        # Line 1: exam title
        fp1 = footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp1.clear()
        ar(fp1, HEADER["footer"], size=9, color=(0x55, 0x55, 0x55))
        # Line 2: 第X頁，共N頁
        fp2 = footer.add_paragraph()
        fp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ar(fp2, '第', size=9, color=(0x55, 0x55, 0x55))
        add_field(fp2, 'PAGE')
        ar(fp2, '頁，共', size=9, color=(0x55, 0x55, 0x55))
        add_field(fp2, 'NUMPAGES')
        ar(fp2, '頁', size=9, color=(0x55, 0x55, 0x55))


def add_page_break(doc):
    p = doc.add_paragraph()
    r = p.add_run()
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    r._r.append(br)


def sec_header(doc, roman, title, note):
    p = doc.add_paragraph()
    ar(p, f"{roman}、{title}（{note}）", bold=True, size=12)


def sec_instr(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    ar(p, text, size=10, color=(0x55, 0x55, 0x55))


def render_options(doc, opt_strs):
    """Render 4 options: 4-per-line / 2-per-line / 1-per-line depending on length."""
    max_len = max(len(s) for s in opt_strs)

    if max_len <= 14:
        # ── 4 選項一行，tab 等距 ──────────────────────────────
        op = doc.add_paragraph()
        op.paragraph_format.left_indent = HANG
        add_tab_stops(op, *OPT4_TABS)
        ar(op, f"{opt_strs[0]}\t{opt_strs[1]}\t{opt_strs[2]}\t{opt_strs[3]}", size=11)

    elif max_len <= 44:
        # ── 2 選項一行，左右各半 ─────────────────────────────
        for i in range(0, 4, 2):
            op = doc.add_paragraph()
            op.paragraph_format.left_indent = HANG
            add_tab_stops(op, OPT2_TAB)
            ar(op, f"{opt_strs[i]}\t{opt_strs[i+1]}", size=11)

    else:
        # ── 每選項各佔一行，換行對齊選項文字 ─────────────────
        for s in opt_strs:
            op = doc.add_paragraph()
            op.paragraph_format.left_indent  = HANG + OPT_HANG
            op.paragraph_format.first_line_indent = -OPT_HANG
            ar(op, s, size=11)


def mc_question(doc, q_num, q_text, opts):
    """Render a single multiple-choice question + options + blank line."""
    lines = q_text.split('\n')

    qp = doc.add_paragraph()
    qp.paragraph_format.left_indent       = HANG
    qp.paragraph_format.first_line_indent = -HANG
    ar(qp, f"{q_num}. (      )　{lines[0]}", size=11)

    for extra in lines[1:]:
        lp = doc.add_paragraph()
        lp.paragraph_format.left_indent = HANG
        ar(lp, extra, size=11)

    labels   = ['A', 'B', 'C', 'D']
    opt_strs = [f"({labels[i]}) {opts[i]}" for i in range(4)]
    render_options(doc, opt_strs)
    doc.add_paragraph()   # 題與題之間空一行


def vocab_box(doc, vocab_list):
    """Render vocab as a single-row bordered table."""
    if not vocab_list:
        return
    table = doc.add_table(rows=1, cols=1)

    # 手動設邊框（避免依賴樣式名稱）
    tbl   = table._tbl
    tblPr = tbl.find(qn('w:tblPr'))
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)

    tblBorders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        tag = OxmlElement(f'w:{edge}')
        tag.set(qn('w:val'),   'single')
        tag.set(qn('w:sz'),    '4')        # 0.5 pt
        tag.set(qn('w:color'), '000000')
        tblBorders.append(tag)
    tblPr.append(tblBorders)

    # 表格寬度撐滿版面
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:w'),    '5000')
    tblW.set(qn('w:type'), 'pct')
    tblPr.append(tblW)

    cell = table.cell(0, 0)
    p    = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # 每個字彙項目以空白字元（全形空格）分隔，使視覺上均勻分布
    ar(p, '　　'.join(vocab_list), size=10)


def reading_passage(doc, p_data):
    """Render one reading passage block: range label → body → vocab box → questions."""
    q_s, q_e = p_data['q_start'], p_data['q_end']
    range_str = f"{q_s} 題" if q_s == q_e else f"{q_s}–{q_e} 題"

    # 範圍標籤（底線、粗體，無「第」字）
    rng_p = doc.add_paragraph()
    run   = ar(rng_p, range_str, bold=True, size=11)
    run.font.underline = True
    doc.add_paragraph()

    # 文章本文（兩端對齊 + 首行縮排）
    is_dialogue = p_data.get('is_dialogue', False)
    for line in p_data['body']:
        bp = doc.add_paragraph()
        bp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if not is_dialogue:
            bp.paragraph_format.first_line_indent = Cm(0.75)
        ar(bp, line, size=11)

    doc.add_paragraph()

    # 字彙框（有邊框的表格）
    if p_data['vocab']:
        vocab_box(doc, p_data['vocab'])

    doc.add_paragraph()

    # 題目
    q_num = p_data['q_start']
    for q in p_data['qs']:
        qp = doc.add_paragraph()
        qp.paragraph_format.left_indent       = HANG
        qp.paragraph_format.first_line_indent = -HANG
        ar(qp, f"{q_num}. (      )　{q['t']}", size=11)

        opt_strs = [f"({chr(65+i)}) {q['o'][i]}" for i in range(4)]
        render_options(doc, opt_strs)
        doc.add_paragraph()
        q_num += 1


def vocab_fill(doc, q_num, hint, sentence):
    """文意字彙：題號＋提示 [tab] 句子。"""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent        = VOCAB_TAB
    p.paragraph_format.first_line_indent  = -(VOCAB_TAB - HANG)
    add_tab_stops(p, VOCAB_TAB_CM)
    ar(p, f"{q_num}. {hint}\t{sentence}", size=11)
    doc.add_paragraph()


def translation_q(doc, q_num, chinese):
    """整句翻譯：中文句 + 兩行空格供作答。"""
    p1 = doc.add_paragraph()
    p1.paragraph_format.left_indent       = HANG
    p1.paragraph_format.first_line_indent = -HANG
    ar(p1, f"{q_num}. {chinese}", size=11)
    doc.add_paragraph()
    doc.add_paragraph()


def build_answer_key(doc):
    add_page_break(doc)

    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ar(tp, "【教師用答案卷】", bold=True, size=14)
    doc.add_paragraph()

    ar(doc.add_paragraph(), "一、文法選擇　二、閱讀測驗", bold=True, size=11)
    for i in range(0, len(ANSWERS["mc"]), 5):
        row = ANSWERS["mc"][i:i+5]
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        ar(p, "　　".join(f"{n}.（{a}）" for n, a in row), size=11)

    doc.add_paragraph()

    ar(doc.add_paragraph(), "三、文意字彙", bold=True, size=11)
    for i in range(0, len(ANSWERS["vocab"]), 5):
        row = ANSWERS["vocab"][i:i+5]
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        ar(p, "　　".join(f"{n}. {a}" for n, a in row), size=11)

    doc.add_paragraph()

    ar(doc.add_paragraph(), "四、整句翻譯", bold=True, size=11)
    for n, a in ANSWERS["trans"]:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        ar(p, f"{n}. {a}", size=11)


# ══════════════════════════════════════════════════════════════════════
# 主程式
# ══════════════════════════════════════════════════════════════════════

def main():
    doc = Document()

    for sec in doc.sections:
        sec.top_margin    = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin   = Cm(2.5)
        sec.right_margin  = Cm(2.5)

    # 頁尾（每頁底部的學校名稱 + 頁碼）
    setup_footer(doc)

    # 標題列
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ar(h, HEADER["title"], bold=True, size=16)

    f = doc.add_paragraph()
    f.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ar(f, HEADER["fields"], size=12)

    ins = doc.add_paragraph()
    ins.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ar(ins, HEADER["instr"], bold=True, size=11)
    doc.add_paragraph()

    # 一、文法選擇
    sec_header(doc, SEC1["roman"], SEC1["title"], SEC1["note"])
    sec_instr(doc, SEC1["instr"])
    doc.add_paragraph()
    for i, q in enumerate(SEC1["qs"]):
        mc_question(doc, i + 1, q["t"], q["o"])

    # 二、閱讀測驗
    sec_header(doc, SEC2["roman"], SEC2["title"], SEC2["note"])
    doc.add_paragraph()
    for p_data in SEC2["passages"]:
        reading_passage(doc, p_data)

    # 三、文意字彙
    sec_header(doc, SEC3["roman"], SEC3["title"], SEC3["note"])
    sec_instr(doc, SEC3["instr"])
    doc.add_paragraph()
    for i, (hint, sentence) in enumerate(SEC3["qs"]):
        vocab_fill(doc, i + 35, hint, sentence)

    # 四、整句翻譯
    sec_header(doc, SEC4["roman"], SEC4["title"], SEC4["note"])
    sec_instr(doc, SEC4["instr"])
    doc.add_paragraph()
    for i, q in enumerate(SEC4["qs"]):
        translation_q(doc, i + 45, q)

    # 教師答案卷
    build_answer_key(doc)

    doc.save(OUTPUT_FILE)
    print(f"OK: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
