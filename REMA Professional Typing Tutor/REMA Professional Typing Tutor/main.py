import pygame
import os
import json
import win32com.client
import sys

# 1. تثبيت المسار عشان البرنامج يشوف الملفات اللي جنبه
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(BASE_DIR)

def speak(text):
    print(f"نطق: {text}")
    try:
        # استخدام نطق الويندوز المضمون اللي اشتغل معاكي
        speaker = win32com.client.Dispatch("SAPI.SpVoice")
        speaker.Speak(text)
    except:
        pass

def load_levels():
    json_path = os.path.join(BASE_DIR, "data.json")
    # إذا الملف موجود، حاول تقرأه
    if os.path.exists(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
                if data and isinstance(data, list):
                    return data
        except:
            print("خطأ في تنسيق ملف JSON، سيتم استخدام مستويات احتياطية")
    
    # مستويات احتياطية (لو الملف مش موجود أو خربان) عشان البرنامج ما يطلعش KeyError
    return [
        {"name": "1- حروف الارتكاز", "data": "كمنت شسيب"},
        {"name": "2- الصف العلوي", "data": "جحخهع"},
        {"name": "3- الصف السفلي", "data": "ئءؤرلا"}
    ]

def main():
    pygame.init()
    screen = pygame.display.set_mode((900, 700))
    pygame.display.set_caption("REMA SUCCESS 2026")

    levels = load_levels()
    idx = 0
    
    speak("يا ريما، البرنامج اشتغل والمستويات جاهزة!")

    running = True
    while running:
        screen.fill((30, 30, 30))
        font = pygame.font.SysFont("Arial", 50)
        
        # حماية إضافية للوصول للمستويات
        try:
            current_name = levels[idx].get("name", "مستوى بدون اسم")
        except:
            current_name = "خطأ في قراءة المستوى"

        txt_surface = font.render(current_name, True, (255, 255, 255))
        screen.blit(txt_surface, (150, 300))

        for event in pygame.event.get():
            if event.type == pygame.QUIT:
                running = False
            
            if event.type == pygame.KEYDOWN:
                if event.key == pygame.K_DOWN:
                    idx = (idx + 1) % len(levels)
                    speak(levels[idx].get("name", ""))
                elif event.key == pygame.K_UP:
                    idx = (idx - 1) % len(levels)
                    speak(levels[idx].get("name", ""))
                elif event.key == pygame.K_RETURN:
                    speak(f"بدأنا {levels[idx].get('name')}. اكتب: {levels[idx].get('data')}")

        pygame.display.flip()
    pygame.quit()

if __name__ == "__main__":
    main()