from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from bs4 import BeautifulSoup
import time
from openpyxl import Workbook

# Setup Chrome driver
service = Service(r"C:\Program Files\Google\Chrome Dev\Application\chromedriver.exe")
driver = webdriver.Chrome(service=service)

# Function to generate Practo search URL
def generate_url(specialty, city):
    base_url = "https://www.practo.com/search/doctors?"
    query_params = f"results_type=doctor&q=%5B%7B%22word%22%3A%22{specialty}%22%2C%22autocompleted%22%3Atrue%2C%22category%22%3A%22subspeciality%22%7D%5D&city={city}"
    return base_url + query_params

# Specialties list
specialties = [
    "Cardiologist", "Dermatologist", "Neurologist", "Oncologist",
    "General Surgeon", "Orthopedist", "Neurosurgeon",
    "Pediatrician", "Gynecologist/Obstetrician", "Psychiatrist"
]

city = "Pune"

# Store all doctor data
all_doctors = []

# Loop over specialties
for specialty in specialties:
    url = generate_url(specialty, city)
    print(f"Scraping {specialty}...")

    driver.get(url)
    time.sleep(3)

    # Scroll till end
    scroll_pause_time = 2
    last_height = driver.execute_script("return document.body.scrollHeight")

    while True:
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(scroll_pause_time)
        new_height = driver.execute_script("return document.body.scrollHeight")
        if new_height == last_height:
            break
        last_height = new_height

    # Parse page source
    soup = BeautifulSoup(driver.page_source, "html.parser")
    doctor_cards = soup.find_all('div', class_='listing-doctor-card', attrs={'data-qa-id': 'doctor_card'})

    # Extract info
    for card in doctor_cards:
        doctor_name = card.find('h2').text.strip() if card.find('h2') else "N/A"
        hospital_name = card.find('span', {'data-qa-id': 'doctor_clinic_name'}).text.strip() if card.find('span', {'data-qa-id': 'doctor_clinic_name'}) else "N/A"
        locality = card.find('span', {'data-qa-id': 'practice_locality'}).text.strip().rstrip(',') if card.find('span', {'data-qa-id': 'practice_locality'}) else "N/A"
        experience = card.find('span', {'data-qa-id': 'doctor_experience'}).text.strip() if card.find('span', {'data-qa-id': 'doctor_experience'}) else "N/A"
        rating = card.find('span', {'data-qa-id': 'doctor_review_count'}).text.strip() if card.find('span', {'data-qa-id': 'doctor_review_count'}) else "N/A"
        reviews = card.find('span', {'data-qa-id': 'doctor_feedback'}).text.strip() if card.find('span', {'data-qa-id': 'doctor_feedback'}) else "N/A"
        fee = card.find('span', {'data-qa-id': 'consultation_fee'}).text.strip() if card.find('span', {'data-qa-id': 'consultation_fee'}) else "N/A"

        all_doctors.append([
            doctor_name, specialty, hospital_name, locality,
            experience, rating, reviews, fee
        ])

# Close browser
driver.quit()

# Save to Excel
excel_file_name = "pune_doctors_full_data.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "Doctors Data"

# Header row
ws.append([
    "Sl No.", "Doctor Name", "Specialty", "Hospital Name", "Area",
    "Experience", "Ratings", "Reviews Count", "Consultation Fee"
])

# Data rows
for idx, row in enumerate(all_doctors, start=1):
    ws.append([idx] + row)

# Save file
wb.save(excel_file_name)

print(f"Scraping Completed [OK]. Data saved to {excel_file_name}")
