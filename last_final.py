import requests
from bs4 import BeautifulSoup
import pandas as pd
import time
from geopy.geocoders import Nominatim

# geolocator = Nominatim(user_agent="school_locator")
# location = geolocator.geocode("5740 E River Rd, Tucson, Arizona 85750")

# if location:
#     print(f'\n{location.latitude}, {location.longitude}')
# else:
#     print("Coordinates not found")

# Load the Excel file
file_path = 'Schools_data_2025.xlsx'
df = pd.read_excel(file_path)

# Convert the data to a list of dictionaries
school_list = df.to_dict(orient='records')

final_data = []
retry_limit = 15  # Retry limit for failed requests
save_interval = 500  # Save progress after every 500 URLs

# Start processing the URLs from a specific index
start_index = 0
total_urls = len(school_list)

for index, school in enumerate(school_list[start_index:], start=start_index):
    school_name = school.get('School Name')
    National_Ranking = school.get('National Ranking')

    if pd.isna(National_Ranking):
        National_Ranking = 'UNRANKED'

    url = school.get('URL')

    success = False
    retries = 0

    while not success and retries < retry_limit:
        try:
            headers = {
                "authority": "www.usnews.com",
                "method": "GET",
                "path": "/education/best-high-schools/arizona/districts/basis-charter-schools-inc/basis-tucson-north-140137",
                "scheme": "https",
                "accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.7",
                "accept-encoding": "gzip, deflate, br, zstd",
                "accept-language": "en-US,en;q=0.9,en-AU;q=0.8",
                "cache-control": "max-age=0",
                "referer": "https://www.usnews.com/",
                "sec-ch-ua": '"Chromium";v="140", "Not=A?Brand";v="24", "Google Chrome";v="140"',
                "sec-ch-ua-mobile": "?0",
                "sec-ch-ua-platform": '"Windows"',
                "sec-fetch-dest": "document",
                "sec-fetch-mode": "navigate",
                "sec-fetch-site": "same-origin",
                "sec-fetch-user": "?1",
                "upgrade-insecure-requests": "1",
                "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0.0.0 Safari/537.36"
            }
            # Make the GET request to the URL
            response = requests.get(url, headers=headers)

            # Check if the request was successful
            if response.status_code == 200:
                # Parse the HTML content using BeautifulSoup
                soup = BeautifulSoup(response.content, 'html.parser')

                # Extract address and scorecard data
                address_div = soup.find('div', class_='villain-content')
                if address_div:
                    address_pan = address_div.find('p', class_='icCRAl')
                    if address_pan:
                        # Split the text and get the phone number
                        address_text = address_pan.text.strip().split('|')
                        address = address_text[0] if len(address_text) > 0 else 'N/A'
                        zip_pan= soup.find('p' , class_='Paragraph-sc-1iyax29-0 jxXuDw')
                        zip_text=zip_pan.text.strip()
                        zip= zip_text.rsplit(' ', 1)[-1]
                        
                        phone = address_text[1].strip() if len(address_text) > 1 else 'N/A'
                        # Clean the phone number format
                        phone = phone.replace('(', '').replace(')', '').replace('-', '').strip()

                        # Score extraction
                        score_pan = address_div.find('p', class_='hTQVIf')
                        scores = score_pan.text.strip() if score_pan else 'N/A'

                        # Rank extraction
                        ranking_div = soup.find('div', class_='Rankings__StyledIconPlugin-sc-1sk5etp-1')
                        if ranking_div:
                            ul = ranking_div.find('ul', class_='RankingList__ListStyled-sc-7e61t7-0')
                            lists = ul.find_all('li') if ul else []

                            # Get the last two ranking lists
                            if len(lists) >= 2:
                                last_two_lists = [lists[-1].text.lower(), lists[-2].text.lower()]

                                type1, type2 = "N/A", "N/A"
                                # Check if "charter", "stem", or "magnet" are in the last two lists and assign them to type1 and type2
                                types_found = []
                                for item in last_two_lists:
                                    if "charter" in item:
                                        types_found.append("charter")
                                    if "stem" in item:
                                        types_found.append("stem")
                                    if "magnet" in item:
                                        types_found.append("magnet")

                                # Assign the types to type1 and type2
                                if len(types_found) > 0:
                                    type1 = types_found[0]
                                if len(types_found) > 1:
                                    type2 = types_found[1]

                            else:
                                type1, type2 = "N/A", "N/A"

                        # Extract grades, enrollment, and student-teacher ratio
                        grades = soup.find('strong', {'data-test-id': 'g_grades_served'}).text if soup.find('strong', {'data-test-id': 'g_grades_served'}) else 'N/A'
                        enrollment = soup.find('strong', {'data-test-id': 'ccd_member'}).text if soup.find('strong', {'data-test-id': 'ccd_member'}) else 'N/A'
                        student_teacher_ratio = soup.find('strong', {'data-test-id': 'student_teacher_ratio_rounded'}).text if soup.find('strong', {'data-test-id': 'student_teacher_ratio_rounded'}) else 'N/A'

                        # Helper function for safe extraction
                        def safe_get_text(soup_obj, tag, attrs=None, index=None):
                            try:
                                if index is not None:  # for lists like find_all
                                    elements = soup_obj.find_all(tag, attrs or {})
                                    if len(elements) > index:
                                        return elements[index].get_text(strip=True)
                                    return "N/A"
                                else:  # for single find
                                    element = soup_obj.find(tag, attrs or {})
                                    return element.get_text(strip=True) if element else "N/A"
                            except Exception:
                                return "N/A"


                        # --------- student population section --------------------
                        student_population_section = soup.find('section', id="students_teachers_section_2nd_part")
                        total_eco_disadvantaged = safe_get_text(student_population_section, 'p', {'class': 'Paragraph-sc-1iyax29-0 RowSection__Value-x1guu2-6 gAEpb huxZgv t4'}, 0)
                        free_lunch = safe_get_text(student_population_section, 'p', {'class': 'Paragraph-sc-1iyax29-0 RowSection__Value-x1guu2-6 gAEpb huxZgv t4'}, 1)
                        reduced_price = safe_get_text(student_population_section, 'p', {'class': 'Paragraph-sc-1iyax29-0 RowSection__Value-x1guu2-6 gAEpb huxZgv t4'}, 2)

                        # -------------- Readiness Index ----------------------
                        readiness_Section = soup.find('section', id="test_scores_section")
                        readiness = safe_get_text(readiness_Section, 'p', {'class': 'Paragraph-sc-1iyax29-0 RowSection__Value-x1guu2-6 gAEpb huxZgv t4'})

                        # ---------- student score ----------------
                        score_section = soup.find('section', id='student_performance_section')
                        percentile_score_on_atc = safe_get_text(score_section, "strong", {"data-test-id": "pctst_pi"})

                        # ----------------- student performance section ---------------
                        student_performence_sections = soup.findAll('section', id='student_performance_section')
                        Percentage_of_Underserved_Students_Who_Are_Proficient = 'N/A'
                        Percentage_of_Non_Underserved_Students_Who_Are_Proficient = 'N/A'
                        Gap_Between_School_and_State_Among_Underserved_Students = 'N/A'

                        if len(student_performence_sections) >= 2:
                            # Take the second section if it exists
                            perf_section = student_performence_sections[1]
                            Percentage_of_Underserved_Students_Who_Are_Proficient = safe_get_text(perf_section, 'strong', {"data-test-id": "ramp"})
                            Percentage_of_Non_Underserved_Students_Who_Are_Proficient = safe_get_text(perf_section, 'strong', {"data-test-id": "non_ramp"})
                            Gap_Between_School_and_State_Among_Underserved_Students = safe_get_text(perf_section, 'strong', {"data-test-id": "disad_gap"})

                        # student_performence_section = soup.findAll('section', id='student_performance_section')
                        # if student_performence_section:
                        #     Percentage_of_Underserved_Students_Who_Are_Proficient = safe_get_text(student_performence_section[1], 'strong', {"data-test-id": "ramp"})
                        #     Percentage_of_Non_Underserved_Students_Who_Are_Proficient = safe_get_text(student_performence_section[1], 'strong', {"data-test-id": "non_ramp"})
                        #     Gap_Between_School_and_State_Among_Underserved_Students = safe_get_text(student_performence_section[1], 'strong', {"data-test-id": "disad_gap"})
                        #     # p=student_performence_section.find('p' ,class_='Paragraph-sc-1iyax29-0 RowSection__Value-x1guu2-6 gAEpb huxZgv t4')
                        #     # a= student_performence_section.find('strong', {"data-test-id": "ramp"})
                        # else:
                        #     Percentage_of_Non_Underserved_Students_Who_Are_Proficient = 'N/A'
                        #     Percentage_of_Non_Underserved_Students_Who_Are_Proficient = 'N/A'
                        #     Gap_Between_School_and_State_Among_Underserved_Students = 'N/A'
                        # --------------- college ready performance --------------------
                        collage_ready_section = soup.find('section', id='college_ready_section')
                        National_Percentile_on_College_level_Exams = safe_get_text(collage_ready_section, 'strong', {"data-test-id": "pctnat_cri"})
                        Exam_Used_for_Index = safe_get_text(collage_ready_section, 'strong', {"data-test-id": "ap_ib_source"})

                        # ---------------- advance placement section ------------------
                        advance_placement_section = soup.find('section', id='advanced_placement_section')
                        if advance_placement_section != None:
                            Proportion_of_12th_Grade_Class_Who_Took_an_Exam = safe_get_text(advance_placement_section, 'strong', {"data-test-id": "v_ap_participation_rate"})
                            Proportion_of_12th_Grade_Class_Who_Scored_3_on_an_Exam = safe_get_text(advance_placement_section, 'strong', {"data-test-id": "v_ap_qa_participation_rate"})
                            Exam_Takers_in_12th_Grade_Class_Who_Scored_3_on_an_Exam = safe_get_text(advance_placement_section, 'strong', {"data-test-id": "v_ap_participant_passing_rate"})
                            Exam_Pass_Rate = safe_get_text(advance_placement_section, 'strong', {"data-test-id": "v_ap_exam_pass_rate"})
                        else:
                            advance_placement_section = soup.find('section', id='international_baccalaureate_section')
                            Proportion_of_12th_Grade_Class_Who_Took_an_Exam = safe_get_text(advance_placement_section, 'strong', {"data-test-id": "v_ib_participation_rate"})
                            Proportion_of_12th_Grade_Class_Who_Scored_3_on_an_Exam = safe_get_text(advance_placement_section, 'strong', {"data-test-id": "v_ib_qa_participation_rate"})
                            Exam_Takers_in_12th_Grade_Class_Who_Scored_3_on_an_Exam = safe_get_text(advance_placement_section, 'strong', {"data-test-id": "v_ib_participant_passing_rate"})
                            Exam_Pass_Rate = safe_get_text(advance_placement_section, 'strong', {"data-test-id": "v_ib_exam_pass_rate"})

                        # ------------------- school data section --------------------------
                        school_data_section = soup.find('section', id='school_data_section')
                        Graduation_Rate = safe_get_text(school_data_section, 'strong', {"data-test-id": "gradrate"})
                        Grades_Served = safe_get_text(school_data_section, 'strong', {"data-test-id": "g_grades_served"})
                        settting = safe_get_text(school_data_section, 'strong', {"data-test-id": "ulocal"})
                        Charter_School = safe_get_text(school_data_section, 'strong', {"data-test-id": "chartr"})
                        Full_Time_Equivalent_Teachers = safe_get_text(school_data_section, 'strong', {"data-test-id": "fte"})

                        # -------------------- district section -----------------------------
                        district_section = soup.find('section', id='district_section')
                        Total_Schools = safe_get_text(district_section, 'strong', {"data-test-id": "district_number_of_schools"})
                        Total_Students = safe_get_text(district_section, 'strong', {"data-test-id": "district_number_of_students_enrolled"})
                        College_Readiness_district_average = safe_get_text(district_section, 'strong', {"data-test-id": "district_average_college_readiness"})
                        Proficient_in_Reading_district_average = safe_get_text(district_section, 'strong', {"data-test-id": "district_percent_proficient_in_english"})
                        Proficient_in_Mathematics_district_average = safe_get_text(district_section, 'strong', {"data-test-id": "district_percent_proficient_in_math"})
                        Proficient_in_Science_district_average = safe_get_text(district_section, 'strong', {"data-test-id": "district_percent_proficient_in_science"})






                        final_data.append({
                            'url' : url,
                            'School Name': school_name,
                            'National Ranking': National_Ranking,
                            'Address': address,
                            'Zip' : zip,
                            'Phone': phone,
                            'Score': scores,
                            'Type 1': type1,
                            'Type 2': type2,
                            'Grades': grades,
                            'Grades 9-12 Enrollment': enrollment,
                            'Student-Teacher Ratio': student_teacher_ratio,
                            'Total Economically Disadvantaged (% of total) ' : total_eco_disadvantaged,
                            'Free Lunch Program (% of total) ': free_lunch,
                            'Reduced-Price Lunch Program (% of total) ': reduced_price,
                            'College Readiness Index ' : readiness,
                            'Percentile Score on ACT and AzSCI ' : percentile_score_on_atc,
                            'Percentage of Underserved Students Who Are Proficient ' : Percentage_of_Underserved_Students_Who_Are_Proficient,
                            'Percentage of Non-Underserved Students Who Are Proficient ' : Percentage_of_Non_Underserved_Students_Who_Are_Proficient,
                            'Gap Between School and State Among Underserved Students ' : Gap_Between_School_and_State_Among_Underserved_Students,
                            'National Percentile on College-level Exams' : National_Percentile_on_College_level_Exams,
                            'Exam(s) Used for Index ':  Exam_Used_for_Index,
                            'Proportion of 12th Grade Class Who Took an Exam ': Proportion_of_12th_Grade_Class_Who_Took_an_Exam,
                            'Proportion of 12th Grade Class Who Scored 3+ on an Exam ': Proportion_of_12th_Grade_Class_Who_Scored_3_on_an_Exam,
                            'Exam Takers in 12th Grade Class Who Scored 3+ on an Exam ': Exam_Takers_in_12th_Grade_Class_Who_Scored_3_on_an_Exam,
                            'Exam Pass Rate ': Exam_Pass_Rate,
                            'Graduation Rate' : Graduation_Rate,
                            'Setting' : settting,
                            'Charter School ' : Charter_School,
                            'Full-Time Equivalent Teachers' : Full_Time_Equivalent_Teachers,
                            'Total Schools': Total_Schools,
                            'Total Students': Total_Students,
                            'College Readiness (district average)' : College_Readiness_district_average,
                            'Proficient in Reading (district average)' :Proficient_in_Reading_district_average,
                            'Proficient in Mathematics (district average)' : Proficient_in_Mathematics_district_average,
                            'Proficient in Science (district average)': Proficient_in_Science_district_average,
                        })

                success = True  # Mark the request as successful

            else:
                print(f"Failed to fetch the page for {school_name}. Status Code: {response.status_code}")
                retries += 1
                time.sleep(2 * retries)  # Exponential backoff

        except Exception as e:
            print(f"Error fetching data for {school_name}: {e}")
            retries += 1
            time.sleep(2 * retries)  # Exponential backoff

    # Print progress
    print(f"Processed {index + 1}/{total_urls} URLs")

    # Save progress after every 'save_interval' URLs
    if (index + 1) % save_interval == 0:
        temp_df = pd.DataFrame(final_data)
        temp_df.to_excel(f'School_data_progress_{index + 1}.xlsx', index=False)
        print(f"Progress saved at {index + 1} URLs")

# Final save of the data
final_df = pd.DataFrame(final_data)
final_df.to_excel('Schools_data.xlsx', index=False)
print('Done')
