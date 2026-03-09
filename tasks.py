import csv
import json
from pathlib import Path
from openpyxl import Workbook, load_workbook

# 1. Dziennik użytkownika: Napisz program, który w pętli prosi użytkownika o wpisanie jednej
# linii tekstu. Każda wpisana linia powinna być dopisywana (tryb 'a' ) do pliku
# dziennik.txt . Program kończy działanie, gdy użytkownik wpisze "koniec".

def task_1():  
    with open("dziennik.txt", mode="a", encoding="UTF-8") as f:
        while True:
            line = input("Wpisz linię tekstu: ")

            if line.strip() == "koniec":
                print("Bye bye")
                break

            f.write(f"{line}\n")


# 2. Licznik słów: Stwórz program, który pyta o nazwę pliku, odczytuje go, a następnie zlicza i
# wyświetla całkowitą liczbę słów w tym pliku. Obsłuż błąd FileNotFoundError , jeśli plik nie
# istnieje.

def task_2():
    filename = input("Podaj nazwę pliku: ").strip()

    try:
        with open(filename, mode="r", encoding="UTF-8") as f:
            words = f.read().split()
            print(f"Plik ma {len(words)} słów")

    except FileNotFoundError:
        print("Plik nie istnieje")
    except PermissionError:
        print("Brak uprawnień do pliku")
    except Exception as e:
        print(f"Wystąpił inny nieoczekiwany błąd: {e}")

# 3. Konfiguracja w JSON: Stwórz słownik Pythona z ustawieniami aplikacji, np.
# konfiguracja = {"uzytkownik": "admin", "motyw": "ciemny", "rozdzielczosc":
# [1920, 1080]} . Zapisz ten słownik do pliku config.json z wcięciami i poprawnym
# kodowaniem polskich znaków.

def task_3():
    konfiguracja = {"uzytkownik": "admin", "motyw": "ciemny", "rozdzielczosc":[1920, 1080]}

    with open("lesson_9/config.json", "w", encoding="utf-8") as f:
        json.dump(konfiguracja, f, indent=4, ensure_ascii=False)

# --- Deserializacja (JSON -> Python) ---
# 4. Odczyt konfiguracji: Napisz program, który odczytuje plik config.json z poprzedniego
# zadania i wyświetla komunikat: Witaj, [uzytkownik]! Twój motyw to [motyw].

def task_4():
    try:
        with open("lesson_9/config.json", "r", encoding="utf-8") as f:
            data = json.load(f)

        print(f"Witaj, {data["uzytkownik"]}! Twój motyw to {data["motyw"]}")

    except FileNotFoundError:
        print("Plik nie istnieje")
    except PermissionError:
        print("Brak uprawnień do pliku")
    except Exception as e:
        print(f"Wystąpił inny nieoczekiwany błąd: {e}")

# 5. Eksport do CSV: Masz listę słowników: produkty = [{"nazwa": "Mleko", "cena":
# 3.50}, {"nazwa": "Chleb", "cena": 4.20}] . Zapisz te dane do pliku produkty.csv ,
# gdzie pierwszy wiersz to nagłówki ("nazwa", "cena").

def task_5():
    produkty = [
        {"nazwa": "Mleko", "cena": 3.50}, 
        {"nazwa": "Chleb", "cena": 4.20}
    ]

    with open("lesson_9/produkty.csv", "w", newline="", encoding="utf-8") as f:
        produkty_csv = []
        produkty_csv.append(produkty[0])

        for produkt in produkty:
            produkty_csv.append(produkt.values())

        writer = csv.writer(f, delimiter=',')
        writer.writerows(produkty_csv)
    
# 6. Import z CSV: Napisz program, który odczytuje plik produkty.csv i oblicza sumę cen
# wszystkich produktów. Użyj csv.DictReader , aby łatwiej odwoływać się do kolumn po
# nazwach.

def task_6():
    total = 0
    try:
        with open("produkty.csv", "r") as f:
            reader = csv.DictReader(f)        
            for row in reader:
                total += float(row["cena"])
        print(f"Suma cen wszystkich produktów wynosi {total}")

    except FileNotFoundError:
        print("Plik nie istnieje")

    except PermissionError:
        print("Brak uprawnień do pliku")

    except Exception as e:
        print(f"Wystąpił inny nieoczekiwany błąd: {e}")

# 7. Tworzenie struktury folderów: Użyj modułu pathlib , aby napisać skrypt, który tworzy
# strukturę folderów: Projekt/src , Projekt/data , Projekt/docs .

def task_7():
    main_path = Path("Projekt")
    directories = ["src", "data", "docs"]

    for directory in directories:
        path = main_path / directory
        path.mkdir(parents=True, exist_ok=True)

# 8. Wyszukiwarka logów: Wyobraź sobie, że masz duży plik log.txt . Napisz program, który
# pyta użytkownika o szukane słowo (np. "ERROR") i zapisuje wszystkie linie zawierające to
# słowo do nowego pliku wyniki_wyszukiwania.txt .

def task_8():
    file_name_1 = "log.txt"
    file_name_2 = "wyniki_wyszukiwania.txt"
    
    word = input("Podaj słowo do wyszukania: ")
    logs = []
    try:
        with open(file_name_1, "r", encoding="utf-8") as file_to_read:
            for line in file_to_read.readlines():
                if word in line:
                    logs.append(line)
        
        with open(file_name_2, "a", encoding="utf-8") as file_to_write:        
            file_to_write.writelines(logs)

    except FileNotFoundError:
        print("Plik nie istnieje")
    except PermissionError:
        print("Brak uprawnień do pliku")
    except Exception as e:
        print(f"Wystąpił inny nieoczekiwany błąd: {e}")
            
# 9. Prosty arkusz kalkulacyjny: Używając openpyxl , stwórz plik finanse.xlsx . W
# pierwszej kolumnie umieść nazwy wydatków (np. "Czynsz", "Jedzenie"), a w drugiej ich
# wartości. W komórce poniżej wartości oblicz i wstaw sumę wszystkich wydatków, używając
# formuły Excela (np. =SUM(B1:B2) ).

# --- Zapis do pliku Excel ---
# wb = Workbook()
# ws = wb.active # Aktywny arkusz
# ws.title = "Użytkownicy"
# ws.append(["Imię", "Wiek"]) # Dodaj nagłówek
# ws.append(["Anna", 25])
# ws.append(["Piotr", 32])

# wb.save("uzytkownicy.xlsx")
# # --- Odczyt z pliku Excel ---
# wb_odczyt = load_workbook("uzytkownicy.xlsx")
# ws_odczyt = wb_odczyt.active
# for wiersz in ws_odczyt.iter_rows(values_only=True):
# print(wiersz)

def task_9():
    wb = Workbook()
    ws = wb.active
    ws.title = "Finanse"
    ws.append(["Wydatek", "Koszt"])
    ws.append(["Czynsz", 2000])
    ws.append(["Energia", 850])
    ws.append(["Woda", 320])
    ws.append(["Jedzenie", 2500])
    ws.append(["suma wydatków:", "=SUM(B2:B5)"])

    wb.save("finanse.xlsx")

# 10. Mini-projekt: Lista zadań: Stwórz prostą aplikację do zarządzania listą zadań. Program
# powinien:
# Przy starcie próbować wczytać zadania z pliku zadania.json .
# Pozwalać użytkownikowi dodać nowe zadanie.
# Pozwalać wyświetlić wszystkie zadania.
# Przy zamknięciu (lub na polecenie) zapisywać aktualną listę zadań do pliku
# zadania.json

def task_10():
    def save_tasks(file_name, tasks):
        with open(file_name, "w", encoding="utf-8") as f:
            json.dump(tasks, f, indent=4, ensure_ascii=False)
            print("Zadania pomyślnie zapisano do pliku!")

    def read_tasks(file_name):
        try:
            with open(file_name, "r", encoding="utf-8") as f:
                tasks = json.load(f)
                
        except FileNotFoundError:
            print("Plik nie istnieje, ale możesz utworzyc zadania")
            tasks = []

        return tasks

    def main():
        file_name = "lesson_9/zadania.json"
        tasks = read_tasks(file_name)

        print("Program do zarządzania zadaniami")

        while True:
            try:
                choice = int(input("Wpisz odpowiedni nr: 1-Dodaj zadanie, 2-wyswietl zadania, 3-zapisz aktualne zadania do pliku "))

                if choice not in [1, 2, 3]:
                    print("Podano złą liczbę!")
                    continue

                if choice == 1:
                    new_task = input("Wpisz zadanie do dodania ").strip()

                    if not new_task:
                        print("Nie wpisano zadania do dodania!")
                        continue

                    tasks.append(new_task)

                elif choice == 2:
                    if not tasks:
                        print("Nie ma aktualnie żadnych zadań!")
                        continue

                    print("Aktualna lista zadań:")
                    for i, task in enumerate(tasks, 1):
                        print(f"{i}. {task}")

                elif choice == 3:
                    save_tasks(file_name, tasks)

            except ValueError:
                print("Nie podano liczby!")

            except KeyboardInterrupt:
                save_tasks(file_name, tasks)
    
    main()

task_10()