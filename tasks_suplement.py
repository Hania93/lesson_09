# Ćwiczenie S1: Notatnik jednorazowy
# Napisz program, który pobiera od użytkownika tekst (wiele linii — do wpisania "koniec") i
# zapisuje go do pliku "notatka.txt" w trybie "w". Po zapisaniu wyświetl komunikat z liczbą
# zapisanych linii.
# Wskazówka: Zbieraj linie do listy, potem zapisz "\\n".join(linie) do pliku. Liczba linii to len(linie).

import csv
import json
from pathlib import Path
from openpyxl import Workbook, load_workbook


def task_1():
    end = False
    text_lines = []

    while not end:
        line = input("Wpisz tekst: ")

        if line == "koniec":
            break

        text_lines.append(line)
    
    with open("notatka.txt", mode="w", encoding="utf-8") as f:
        f.write("\n".join(text_lines))
        print(f"Zapisano {len(text_lines)} linii do pliku")  

# Ćwiczenie S2: Zliczanie znaków
# Napisz program, który czyta plik i wyświetla: liczbę znaków, liczbę słów i liczbę linii. Obsłuż
# FileNotFoundError.
# Wskazówka: Znaki: len(tekst), slowa: len(tekst.split()), linie: len(tekst.splitlines()).

def task_2():
    file_name = "notatka.txt"
    try:
        with open(file_name, mode="r", encoding="utf-8") as f:
            text = f.read()
            chars = len(text)
            words = len(text.split())
            lines = len(text.splitlines())

            print(f"Plik o nazwie {file_name} zawiera {chars} znaków, {words} słów, i {lines} linii")

    except FileNotFoundError:
        print("Błąd! Plik o takiej nazwie nie istnieje!")

# Ćwiczenie S3: Kopiowanie pliku
# Napisz program kopiujący zawartość jednego pliku do drugiego. Pobierz nazwy plików od
# użytkownika. Obsłuż FileNotFoundError.
# Wskazówka: Przeczytaj plik zrodlowy (.read()), zapisz do docelowego (.write()).
# Poziom 2: JSON, CSV, pathlib

def task_3():
    file_1 = ''
    file_2 = ''

    while not file_1:
        file_1 = input("Podaj nazwę pliku, który chcesz skopiować: ").strip()

    while not file_2:
        file_2 = input("Podaj nazwę pliku, do którego chcesz wkleić zawartość powyższego pliku: ").strip()

    try:
        with open(file_1, mode="r", encoding="utf-8") as f:
            text = f.read()
            
        with open(file_2, mode="w", encoding="utf-8") as f:
            f.write(text)
    except FileNotFoundError:
        print("Nie znaleziono pliku o takiej nazwie!")

# Ćwiczenie S4: Lista kontaktów w JSON
# Napisz program przechowujący kontakty (imie, telefon, email) w pliku JSON. Funkcje: dodaj
# kontakt, wyświetl wszystkie, wyszukaj po imieniu. Dane = lista słowników.
# Wskazówka: Wczytaj listę z JSON przy starcie, zapisz po każdej zmianie. Wyszukiwanie: pętla for
# z if.

def task_4():
    def load_contacts(file_name):
        try:
            with open(file_name, mode="r", encoding="utf-8") as f:
                contacts = json.load(f)
                if contacts:               
                    print("Załadowano kontakty z pliku!")
                else:
                    print("W pliku nie było żadnych kontaków. Lista jest pusta!")

        except FileNotFoundError:        
            contacts = []
            print("Nie znaleziono takiego pliku! Lista kontaktów jest pusta.")

        return contacts

    def save_contacts(file_name, contacts):
        with open(file_name, mode="w", encoding="utf-8") as f:
            json.dump(contacts, f, indent=4, ensure_ascii=False)
            print(f"Zapisano listę kontaktów do pliku {file_name}.")
    
    def show_contacts(contacts):
        if not contacts:
            print("Lista kontaktów jest pusta")
            return

        print("Lista kontaktów:")
        for i, contact in enumerate(contacts, start=1):
            print(f"{i}. {contact["firstname"]}, tel: {contact["phone"]}, email: {contact["email"]}")

    def add_contact(contacts):
        print("Dodawanie kontaktu.")
        firstname = input("Podaj imię do kontaktu").strip()
        phone = input("Podaj tel do kontaktu").strip()
        email = input("Podaj email do kontaktu").strip()

        if not firstname or not phone or not email:
            print("Błąd! Nie podałeś wszystkich wartości! Nie można dodać kontaktu!")
            return

        new_contact = {
            "firstname": firstname,
            "phone": phone,
            "email": email
        }
        contacts.append(new_contact)

    def find_contact(contacts):
        firstname = input("Podaj imie do wyszukania.").strip()
        if not firstname:
            print("Nie podano imienia do wyszukania!")
            return
        
        for contact in contacts:
            if contact["firstname"] == firstname:
                print(f"Znaleziony kontakt: {contact["firstname"]}, tel: {contact["phone"]}, email: {contact["email"]}")
                break
        else:
            print("Nie znaleziono kontaktu z podanym imieniem!")

    def main():
        contacts = load_contacts("contacts.json")

        while True:
            try:
                choice = int(input("Wybierz, co chcesz zrobić, 1 - wyświetl kontakty, 2 - dodaj kontakt, 3 - wyszukaj po imieniu "))

                if choice not in [1, 2, 3]:
                    continue

                if choice == 1:
                    show_contacts(contacts)

                elif choice == 2:
                    add_contact(contacts)
                    save_contacts("contacts.json", contacts)
                
                elif choice == 3:
                    find_contact(contacts)

            except ValueError:
                print("Błąd! Nie podałeś liczby!")
                continue

            except KeyboardInterrupt:
                print("Koniec pracy programu.")
                save_contacts("contacts.json", contacts)
                return
    main()

# Ćwiczenie S5: Konwerter CSV na JSON
# Napisz program, który czyta plik CSV (z nagłówkami) i zapisuje dane jako JSON. Użyj
# csv.DictReader do odczytu i json.dump do zapisu.
# Wskazówka: csv.DictReader daje słowniki. Zbierz je do listy: dane = list(reader). Zapisz listę jako
# JSON.

def task_5():
    try:
        with open("produkty.csv", "r") as f:
            reader = csv.DictReader(f)        
            data = list(reader)
            print("Pomyślnie wczytano dane z pliku csv.")

        with open("produkty.json", "w") as f:
            json.dump(data, f, indent=4, ensure_ascii=False)
            print("Pomyślnie zapisano dane do pliku csv.")        

    except FileNotFoundError:
        print("Plik nie istnieje")

# Ćwiczenie S6: Raport z folderu
# Używając pathlib, napisz program który dla podanego folderu wyświetla: liczbę plików, liczbę
# podfolderów, łączny rozmiar plików. Użyj Path.iterdir(), .is_file(), .is_dir(), .stat().st_size.
# Wskazówka: Path("folder").iterdir() daje wszystkie elementy folderu. Sprawdzaj .is_file() i .is_dir()
# w pętli.

def task_6():
    folder = "."
    directory = Path(folder)
    files_count = 0
    dirs_count = 0
    files_size = 0

    for dir in directory.iterdir():
        if dir.is_file():
            files_count += 1
            files_size += dir.stat().st_size
        elif dir.is_file():
            dirs_count += 1

    print(f"Folder {folder} posiada {files_count} plików, {dirs_count} podfolderów, a rozmiar łączny jego plików wynosi: {files_size}")

# Ćwiczenie S7: Filtrowanie CSV
# Masz plik "uczniowie.csv" z kolumnami: imie, klasa, srednia. Napisz program, który czyta plik i
# tworzy nowy "najlepsi.csv" zawierający tylko uczniów ze średnią powyżej 4.0.
# Wskazówka: DictReader do odczytu, DictWriter do zapisu. Filtruj: if float(wiersz["srednia"]) > 4.0   

def task_7():
    try:        
        best_students = []

        with open("uczniowie.csv", "r") as f_read:
            reader = csv.DictReader(f_read)
            print("Pomyślnie wczytano dane z pliku csv.")     
        
            for student in reader:                
                if float(student["srednia"]) > 4.0:
                    best_students.append(student)
                
        with open("najlepsi.csv", "w") as f_save:
            writer = csv.DictWriter(f_save, fieldnames=best_students[0].keys())
            writer.writeheader()
            writer.writerows(best_students)

            print("Pomyślnie zapisano dane do pliku csv.")        

    except FileNotFoundError:
        print("Plik nie istnieje")

# Ćwiczenie S8: Menedżer wydatków
# Stwórz program z menu:
# Dodaj wydatek (nazwa + kwota)
# Wyświetl wszystkie wydatki
# Pokaż sumę wydatków
# Eksportuj do CSV
# Zapisz i wyjdź
# Dane przechowuj w JSON (lista słowników). Eksport do CSV z nagłówkami "nazwa" i "kwota".
# Wskazówka: Łączysz wzorce z sekcji 2.2, 2.6 i 2.7. Menu w while True, dane w JSON, eksport z
# csv.DictWriter.

def task_8():
    JSON_EXPENSES = "expenses.json"
    CSV_EXPENSES = "expenses.csv"

    def load_expenses(file_name = JSON_EXPENSES):
        try:
            with open(file_name, "r", encoding="utf-8") as f:
                expenses = json.load(f)

                if not expenses:
                    print("W pliku nie było żadnych wydatków. Lista wydatków jest pusta")
                else:
                    print("Wydatki zostały wczytane z pliku!")

        except FileNotFoundError:
            print("Nie znaleziono takiego pliku! Lista wydatków jest pusta.")
            expenses = []

        return expenses
    
    def save_expenses(expenses, file_name = JSON_EXPENSES):
        with open(file_name, "w", encoding="utf-8") as f:
                json.dump(expenses, f, indent=4, ensure_ascii=False)
                print("\nWyjście z programu. Wydatki pomyślnie zapisano do pliku!")

    def export_expenses_to_csv(expenses, file_name = CSV_EXPENSES):
        expenses_csv = []

        for expense in expenses:
            expenses_csv.append(expense.values())

        with open(file_name, "w", encoding="utf-8", newline="") as f:
            writer = csv.writer(f, delimiter=",")
            writer.writerow(expenses[0])
            writer.writerows(expenses_csv)
        print("\nWydatki pomyślnie zapisane do pliku CSV")

    def add_expense(expenses):
        print("\nDodawanie nowego wydatku.")

        expense_name = ""

        while not expense_name:
            expense_name = input("Podaj nazwę tworzonego wydatku: ").strip()

        while True:
            try:
                expense_cost = float(input("Podaj kwotę tworzonego wydatku: "))
                break
            except ValueError:
                print("Błąd! Nie podałeś liczby!")

        expenses.append({
            "name": expense_name,
            "cost": expense_cost
        })

        print("Utworzono nowy wydatek!")

        

    def show_expenses(expenses):
        print("\nLista wydatków:")

        for i, expense in enumerate(expenses, start=1):
            print(f"{i}. {expense["name"]}: {expense["cost"]}")

    def show_sum_expenses(expenses):
        print("\nSuma wszystkich wydatków:")
        sum_expenses = 0

        for expense in expenses:
            sum_expenses += expense["cost"]

        print(f"{sum_expenses}")

        
    def main():       
        print("Witaj w menedżerze wydatków!")

        expenses = load_expenses()

        while True:
            try:
                choice = int(input("\nCo chcesz zrobić? Podaj liczbę." \
                "\n1 - Dodaj wydatek" \
                "\n2 - Wyswietl wszystkie wydatki" \
                "\n3 - Pokaż sumę wydatków" \
                "\n4 - Eksportuj wydatki do pliku CSV" \
                "\n5 - Zapisz i wyjdź\n"))

                if not 1 <= choice <= 5:
                    print("Podałeś nieprawidłową liczbę, podaj liczbe 1-5")
                    continue

                if choice == 1:
                    add_expense(expenses)
                elif choice == 2:
                    show_expenses(expenses)
                elif choice == 3:
                    show_sum_expenses(expenses)
                elif choice == 4:
                    export_expenses_to_csv(expenses)
                elif choice == 5:
                    save_expenses(expenses)
                    break

            except ValueError:
                print("Błąd! Nie podałeś liczby!")

            except KeyboardInterrupt:
                save_expenses(expenses)
                break

    main()

# Ćwiczenie S9: Analizator logów
# Napisz program, który czyta plik "log.txt" i generuje raport:
# Ile linii z "ERROR"
# Ile linii z "WARNING"
# Ile linii z "INFO"
# Zapisz raport do pliku "raport.json" jako słownik: {"ERROR": N, "WARNING": N, "INFO": N}.
# Wskazówka: Dla każdej linii sprawdzaj "in". Zliczaj w słowniku. Na koniec json.dump().

def task_9():
    raport = {
        "ERROR": 0,
        "WARNING": 0,
        "INFO": 0
    }

    try:
        with open("log_s.txt", "r", encoding="utf-8") as f:
            file_lines = f.readlines()

        for line in file_lines:
            for key in raport.keys():
                if key in line:
                    raport[key] += 1
        
        with open("raport.json", "w", encoding="utf-8") as f:
            json.dump(raport, f, indent=4, ensure_ascii=False)
        print(raport)

    except FileNotFoundError:
        print("Nie znaleziono takiego pliku")


# Ćwiczenie S10: Mini-projekt: Książka adresowa z wieloma formatami
# Stwórz program książki adresowej (imie, telefon, email) z menu:
# Dodaj kontakt
# Wyświetl kontakty
# Zapisz jako JSON
# Eksportuj jako CSV
# Eksportuj jako Excel (openpyxl)
# Wczytaj z JSON i wyjdź
# Dane w pamięci jako lista słowników. Trzy formaty eksportu do wyboru.
# Wskazówka: To synteza wszystkich technik z lekcji. Każdy format eksportu to osobna funkcja.
# Menu w while True, dane wczytywane z JSON przy starcie.

def task_10():
    JSON_CONTACTS = "contacts.json"
    CSV_CONTACTS = "contacts.csv"
    EXCEL_CONTACTS = "contacts.xlsx"

    def add_contact(contacts):        
        print("\nDodawanie nowego kontaktu.")

        new_contact = {}

        first_name = input("Podaj imie nowego kontaktu: ").strip()
        while not first_name:
            print("Pole imię nie może być puste!")
            first_name = input("Podaj imie nowego kontaktu: ").strip()

        phone = input("Podaj telefon nowego kontaktu: ").strip()
        while not phone.isdigit():
            print("Pole telefon musi składać się tylko z liczb!")
            phone = input("Podaj telefon nowego kontaktu: ").strip()
        
        email = input("Podaj email nowego kontaktu: ").strip()
        while not '@' in email:
            print("Pole email musi zawierać znak @!")
            email = input("Podaj email nowego kontaktu: ").strip()

        new_contact = {
            "name": first_name,
            "phone": phone,
            "email": email
        }

        contacts.append(new_contact)
        print("Utworzono nowy kontakt!")

    def show_contacts(contacts):
        if not contacts:
            print("Nie ma żadnego kontaktu!")
            return
        
        print("\nLista kontaktów:")

        for i, contact in enumerate(contacts, start=1):
            print(f"{i}. {contact["name"]}: tel: {contact["phone"]}, email:  {contact["email"]}")

    def save_to_json(contacts, file_name = JSON_CONTACTS):
        with open(file_name, "w", encoding="utf-8") as f:
            json.dump(contacts, f, indent=4, ensure_ascii=False)
            print("\nKontakty pomyślnie zapisano do pliku JSON!")


    def export_contacts_to_csv(contacts, file_name = CSV_CONTACTS):
        contacts_csv = []
        for contact in contacts:
            contacts_csv.append(contact.values())
        
        with open(file_name, "w", encoding="utf-8") as f:
            writer = csv.writer(f, delimiter=",")
            writer.writerow(contacts[0])
            writer.writerows(contacts_csv)
        
        print("\nKontakty pomyślnie zapisane do pliku CSV")

    def export_contacts_to_excel(contacts, file_name = EXCEL_CONTACTS):
        wb = Workbook()
        ws = wb.active
        ws.title = "Kontakty"
        ws.append(["Imię", "Telefon", "Email"])

        for contact in contacts:            
            ws.append([contact["name"], contact["phone"], contact["email"]])
        wb.save(file_name)
        print("\nKontakty pomyślnie zapisane do pliku EXCEL")

    def load_contacts(file_name=JSON_CONTACTS):
        try:
            with open(file_name, "r", encoding="utf-8") as f:
                contacts = json.load(f)

            if not contacts:
                print("W pliku nie było żadnych kontaktów. Lista kontaktów jest pusta")
            else:
                print("Kontakty zostały wczytane z pliku!")

        except FileNotFoundError:
            print("Nie znaleziono takiego pliku! Lista kontaktów jest pusta.")
            contacts = []

        return contacts
                
    def main():
        print("=========== KSIĄŻKA ADRESOWA ========")

        contacts = load_contacts()
        while True:
            try:
                choice = int(input("\nCo chcesz zrobić? Podaj liczbę." \
                "\n1 - Dodaj kontakt" \
                "\n2 - Wyswietl wszystkie kontakty" \
                "\n3 - Zapisz jako JSON" \
                "\n4 - Eksportuj kontakty do pliku CSV" \
                "\n5 - Eksportuj kontakty do pliku EXCEL" \
                "\n6 - Zapisz do json i wyjdź\n"))

                if not 1 <= choice <= 6:
                    print("Podałeś nieprawidłową liczbę, podaj liczbe 1-6")
                    continue

                if choice == 1:
                    add_contact(contacts)
                elif choice == 2:
                    show_contacts(contacts)
                elif choice == 3:
                    save_to_json(contacts)
                elif choice == 4:
                    export_contacts_to_csv(contacts)
                elif choice == 5:
                    export_contacts_to_excel(contacts)
                elif choice == 6:
                    save_to_json(contacts)
                    print("Koniec programu. Do zobaczenia!")
                    break

            except ValueError:
                print("Błąd! Nie podałeś liczby!")

            except KeyboardInterrupt:
                save_to_json(contacts)
                print("Koniec programu. Do zobaczenia!")
                break

    main()

task_10()