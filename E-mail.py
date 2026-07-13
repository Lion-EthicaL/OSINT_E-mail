#!/usr/bin/env python3

try:
    import requests
    import re
    import urllib.parse
    import argparse
    from colorama import Fore, init, Style as ColoramaStyle
    import xlsxwriter
    import MailboxValidator
except KeyboardInterrupt:
    print('[!] Detected CTRL + C ...Now exiting!')
    raise SystemExit
except Exception as e:
    print(f'[!] Missing requirements. Error: {e}')
    print('[!] Try running: python3 -m pip install -r requirements.txt')
    raise SystemExit

init()

from requests.packages.urllib3.exceptions import InsecureRequestWarning
requests.packages.urllib3.disable_warnings(InsecureRequestWarning)

Yellow = Fore.LIGHTYELLOW_EX
Reset = Fore.RESET
Red = Fore.RED
Green = Fore.LIGHTGREEN_EX
Blue = Fore.BLUE
White = Fore.LIGHTWHITE_EX
Style = ColoramaStyle.BRIGHT

def display_banner():
    banner_text = r'''
    
              ⡜  ⠀⡜⠀⠀⠀⠀⠀⠀             ⠀⢱⡀ ⠈⣄⠀⠀⠀⠀⠀
  ⠀⠀⠀   ⠀⠀⠀⠀⣰⣿⠃⠀⢠⣿⠃⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠈⣿⡆⠀⠈⢿⣆⠀⠀⠀⠀⠀⠀
      ⠀⠀⠀⠀⠀⢰⣿⠏⠀⠀⣾⡿⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢸⣿⡀⠀⠘⣿⣆⠀⠀⠀⠀⠀
⠀⠀⠀      ⠀⠀⣿⡟⠀⠀⣸⣿⡇⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠸⣿⣧⠀⠀⢻⣿⡄⠀⠀⠀⠀
⠀⠀      ⠀⠀⣸⣿⠇⠀⢀⣿⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⣿⣿⡆⠀⠸⣿⣧⠀⠀⠀⠀
      ⠀⠀⠀⢀⣿⣿⠀⠀⣸⣿⣿⠀⠀⠀⠀⠀⠀  ⠀E-MAIL⠀⠀⠀⠀⠀⠀⠀⠀⠀⣿⣿⣷⠀⠀⣿⣿⡄⠀⠀⠀
⠀      ⠀⠀⣸⣿⣿⠀⠀⠻⢿⣿⣿⣿⡿⠿⠿⠿⢿⣷⣄⣠⡶⡆⢰⢶⣄⣠⣾⡿⠿⠿⠿⠿⣿⣿⣿⣿⠟⠀⠀⢹⣿⣧⠀⠀⠀
⠀      ⠀⠀⣿⣿⣿⠀⠀⠀⠀⣀⣀⣤⣶⣾⣿⣷⣦⣹⣿⣿⣿⣿⣿⣿⣿⣿⣏⣤⣶⣿⣷⣶⣤⣀⣀⠀⠀⠀⠀⢸⣿⣿⡄⠀⠀
    ⠀⠀  ⠸⣿⣿⣿⣶⣶⣾⣿⠿⠟⠛⠋⣉⣉⣙⣛⣿⣿⣿⣿⣿⣿⣿⣿⣿⣿⣛⣉⣉⣉⡉⠛⠛⠿⢿⣿⣶⣶⣾⣿⣿⠇⠀⠀
⠀    ⠀⠀  ⠈⠛⠿⠟⠋⠁⠀⠀⢀⣴⣿⣿⡿⠿⢻⣿⣿⣿⣿⣿⣿⣿⣿⣿⣿⡟⠿⠿⣿⣿⣦⡀⠀⠀⠈⠙⠻⠿⠟⠁⠀⠀⠀
⠀    ⠀⠀⠀⠀  ⠀⠀⠀⠀⢀⣴⣿⡿⠟⠁⢀⣴⣿⡿⣻⣿⣿⣿⣿⣿⣿⣏⢻⣿⣦⣄⠈⠙⢿⣿⣦⣀⠀⠀⠀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀    ⠀⠀  ⣠⣶⣿⡿⠋⠀⢰⣾⣿⡿⠋⠀⣿⣿⣿⣿⣿⣿⣿⣿⠀⠙⢿⣿⣿⣶⠀⠙⠻⣿⣷⣄⠀⠀⠀⠀⠀⠀⠀
      ⠀⠀⠀⠀⣀⣴⣿⣿⠟⠁⠀⠀⠀⣿⣿⣿⡇⠀⠀⣿⣿⣿⣿⣿⣿⣿⣿⠇⠀⠀⣿⣿⣿⠀⠀⠀⠈⠛⢿⣿⣦⣄⠀⠀⠀⠀
      ⢰⣦⣴⣾⣿⡿⠋⠀⠀⠀⠀⠀⠀⣿⣿⣿⡇⠀⠀⢻⣿⣿⣿⣿⣿⣿⣿⠀⠀⠀⣿⣿⣿⠀⠀⠀⠀⠀⠀⠙⠻⣿⣷⣦⣤⡆
      ⠸⣿⣿⡿⠉⠀⠀⠀⠀⠀⠀⠀⠀⣿⣿⣿⡇⠀⠀⠸⣿⣿⣿⣿⣿⣿⡇⠀⠀⠀⣿⣿⣿⠀⠀⠀⠀⠀⠀⠀⠀⠈⢻⣿⣿⡇
      ⠀⣿⣿⡇⠀⠀⠀⠀⠀⠀⠀⠀⠀⣿⣿⣿⡇⠀⠀⠀⢻⣿⣿⣿⣿⡿⠀⠀⠀⠀⣿⣿⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⢸⣿⣿⠃
      ⠀⣿⣿⡇⠀⠀⠀⠀⠀⠀⠀⠀⠀⢹⣿⣿⠀⠀⠀⠀⠈⣿⣿⣿⣿⠃⠀⠀⠀⠀⣿⣿⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⢸⣿⣿⠀
⠀      ⢸⣿⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⢸⣿⣿⡀⠀⠀⠀⠀⠘⣿⣿⠏⠀⠀⠀⠀⠀⣿⣿⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⢸⣿⡿⠀
    ⠀  ⠘⣿⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⢸⣿⣿⡇⠀⠀⠀⠀⠀⠉⠈⠀⠀⠀⠀⠀⠀⣿⣿⡏⠀⠀⠀⠀⠀⠀⠀⠀⠀⣸⣿⡇⠀
      ⠀⠀⢻⣿⡆⠀⠀⠀⠀⠀⠀⠀⠀⠸⣿⣿⡇⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⣿⣿⡇⠀⠀⠀⠀⠀⠀⠀⠀⠀⣿⣿⠀⠀
⠀⠀      ⠘⣿⣇⠀⠀⠀⠀⠀⠀⠀⠀⠀⣿⣿⡇⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⣿⣿⠃⠀⠀⠀⠀⠀⠀⠀⠀⢸⣿⠇⠀⠀
⠀⠀      ⠀⢹⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⢹⣿⡇⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢰⣿⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⣾⡟⠀⠀⠀
⠀⠀      ⠀⠀⢻⣇⠀⠀⠀⠀⠀⠀⠀⠀⠘⣿⣇⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢸⣿⠇⠀⠀⠀⠀⠀⠀⠀⠀⢰⣿⠁⠀⠀⠀
⠀⠀⠀    ⠀  ⠈⢿⡄⠀⠀⠀⠀⠀⠀⠀⠀⢻⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⣼⡿⠀⠀⠀⠀⠀⠀⠀⠀⢀⣿⠃⠀⠀⠀⠀
⠀⠀⠀      ⠀⠀⠈⢿⡀⠀⠀⠀⠀⠀⠀⠀⠈⣿⡆⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢀⣿⠃⠀⠀⠀⠀⠀⠀⠀⠀⣼⠃⠀⠀⠀⠀⠀
⠀⠀⠀      ⠀⠀⠀⠘⠧⠀⠀⠀⠀⠀⠀⠀⠀⢹⣷⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⣸⡟⠀⠀⠀⠀⠀⠀⠀⠀⠰⠃⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀      ⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢻⡆⠀⠀⠀⠀⠀⠀⠀⠀⣠⡿⠁
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀
                  Github: @Lion-EthicaL
                            v2.0.0

💠-Collects E-mails and Performs OSINT on the E-mails
   By Disguise〽
    '''
    print(f"{Yellow}{Style}{banner_text}{White}")

def get_argument():
    parser = argparse.ArgumentParser(description="Email OSINT Crawler")
    parser.add_argument("-d", "--domain", dest='domain', help="Domain to search emails from")
    parser.add_argument("-sm", "--single-mail", dest='mail', help="Single email to perform OSINT")
    parser.add_argument("-iL", "--input-list", dest='list', help="Input emails from a list")
    parser.add_argument("-vs", "--verification-service", dest="verification_service", required=True,
                        help="Verification service: mailbox|no-verification")
    option = parser.parse_args()

    if not option.domain and not option.mail and not option.list:
        parser.error(f"{Red}[-] You need to specify a domain, an email, or an email list{Reset}")
        raise SystemExit
    return option	

def extract_links_from_url(url):
    try:
        headers = {'User-Agent': 'Mozilla/5.0'}
        response = requests.get(url, verify=False, timeout=10, headers=headers)
        return re.findall('(?:href=")(.*?)"', response.text)
    except Exception:
        return []

def extract_mail(url):
    try:	
        headers = {'User-Agent': 'Mozilla/5.0'}
        response = requests.get(url, verify=False, timeout=10, headers=headers)
        return re.findall(r'[\w\.-]+@[\w\.-]+\.\w+', response.text)
    except Exception:
        return []

def crawl_site(start_url, use_verification=False):
    global target_links, mail_data_list, mails_counter
    
    queue = [start_url]
    target_links.append(start_url)
    print(f"{Blue}[*] Starting crawl on: {start_url}{Reset}")

    while queue:
        current_url = queue.pop(0)
        href_links = extract_links_from_url(current_url)
        
        for link in href_links:
            link = urllib.parse.urljoin(current_url, link)

            if target_url in link and link not in target_links:
                target_links.append(link)
                queue.append(link)
                
                mails = extract_mail(link)
                for mail in mails:
                    if not any(d['email'] == mail and d['url'] == link for d in mail_data_list):
                        verification_result = "N/A"
                        google_result = "Checked"

                        if use_verification:
                            check_if_temp = check_if_mail_is_temp(mail)
                            verify_is_mail = single_mail_validator(mail)
                            check_if_free = check_if_mail_is_free(mail)

                            if check_if_temp == 'True':
                                continue
                            
                            if verify_is_mail == 'True':
                                verification_result = "Valid"
                                if check_if_free == 'True':
                                    verification_result += " (Free)"
                                    print(f"[+]{Green} Free e-mail found: {mail}{Reset}")
                                
                                mail_data_list.append({'email': mail, 'url': link, 'verify': verification_result, 'google': google_result})
                                mails_counter += 1
                                serp_stack(mail)
                        else:
                            print(f"{Green}[+] Found an e-mail: {mail} on page >> {link}{Reset}")	
                            print(f"{White}[+] Next searching Google for >> {mail}\n\n")
                            mail_data_list.append({'email': mail, 'url': link, 'verify': verification_result, 'google': google_result})
                            serp_stack(mail)
                            mails_counter += 1

def serp_stack(mail):
    global SERPSTACK_key
    if not SERPSTACK_key: return
    params = {'access_key': SERPSTACK_key, 'query': mail}
    print(f"[+]{Green} Searching for {mail} on Google via Serpstack...{Reset}")
    try:
        api_result = requests.get('http://serpstack.com', params=params, timeout=10)
        api_response = api_result.json()
        if 'search_information' in api_response:
            print("Total results: ", api_response['search_information'].get('total_results', 0))
            for number, result in enumerate(api_response.get('organic_results', []), start=1):
                print("%s. Found on Page Titled >> %s" % (number, result.get('title')))
                print("Page URL >> %s\n\n" % (result.get('url')))
    except Exception as e:
        print(f"{Red}[-] Serpstack API Error: {e}{Reset}")

def single_mail_validator(mail):
    global MAILBOX_key
    if not MAILBOX_key: return 'True'
    try:
        mbv = MailboxValidator.SingleValidation(MAILBOX_key)
        results = mbv.ValidateEmail(mail)
        if results and results.get('error_code') == '': return results.get('status')
    except Exception: pass
    return None

def check_if_mail_is_temp(mail):
    global MAILBOX_key
    if not MAILBOX_key: return 'False'
    try:
        mbv = MailboxValidator.SingleValidation(MAILBOX_key)
        results = mbv.DisposableEmail(mail)
        if results and results.get('error_code') == '': return results.get('is_disposable')
    except Exception: pass
    return None

def check_if_mail_is_free(mail):
    global MAILBOX_key
    if not MAILBOX_key: return 'False'
    try:
        mbv = MailboxValidator.SingleValidation(MAILBOX_key)
        results = mbv.FreeEmail(mail)
        if results and results.get('error_code') == '': return results.get('is_free')
    except Exception: pass
    return None

def generate_report(filename, header_title, data):
    try:
        if not data:
            print(f"{Yellow}[!] No data collected to export.{Reset}")
            return
        workbook = xlsxwriter.Workbook(filename)
        report_worksheet = workbook.add_worksheet('report')
        header_border = workbook.add_format({"bottom":6, "bottom_color":"#ff0000", "top":1, "top_color":"#ff0000", "bold": True})
        
        report_worksheet.write(0, 0, header_title)
        
        second_header_list = ['E-MAIL', 'URL PAGE FOUND ON', 'E-MAIL VERIFICATION RESULT', 'GOOGLE SEARCH RESULT']
        for col_idx, text in enumerate(second_header_list):
            report_worksheet.write(1, col_idx, text, header_border)
            
        row = 2
        for item in data:
            report_worksheet.write(row, 0, item['email'])
            report_worksheet.write(row, 1, item['url'])
            report_worksheet.write(row, 2, item['verify'])
            report_worksheet.write(row, 3, item['google'])
            row += 1
            
        workbook.close()
        print(f"{Green}[+] Report successfully saved to {filename}{Reset}")
    except Exception as e:
        print(f"{Red}[-] Error in generating report: {e}{Reset}")

try:
    display_banner()
    
    target_links = []
    mail_data_list = []
    mails_counter = 0
    
    option = get_argument()
    verification = option.verification_service

    SERPSTACK_key = ""
    MAILBOX_key = ""
    try:
        with open('key.txt', 'r') as api_keys_file:
            lines = api_keys_file.readlines()
            if len(lines) >= 2:
                SERPSTACK_key = lines[0].split(':')[1].strip()
                MAILBOX_key = lines[1].split(':')[1].strip()
    except Exception:
        print(f"{Yellow}[!] Warning: Could not load key.txt properly.{Reset}")

    if option.domain:
        domain = option.domain
        xlsx_file_name = domain + ".xlsx"
        target_url = "https://" + domain
        csv_sheet_header = "REPORT FOR E-MAILS FOUND ON " + domain.upper()
        
        use_v = True if verification == 'mailbox' else False
        crawl_site(target_url, use_verification=use_v)
        
        generate_report(xlsx_file_name, csv_sheet_header, mail_data_list)
        
        print(f"\n{Green}[+] Finished hunting down e-mails and now exiting ...{Reset}")
        print(f"\n{Green}[+] A total of {mails_counter} emails were hunted down.{Reset}")

    elif option.mail:
        serp_stack(option.mail)
        if verification == 'mailbox':
            status = single_mail_validator(option.mail)
            print(f"[+] Verification Status: {status}")

    elif option.list:
        path = option.list
        try:
            with open(path, 'r') as file:
                for line in file:
                    mail = line.strip()
                    if mail:
                        serp_stack(mail)
                        if verification == 'mailbox':
                            single_mail_validator(mail)
                        print("\n\n")
        except FileNotFoundError:
            print(f"{Red}[-] Error: File {path} not found.{Reset}")
except KeyboardInterrupt:
    print(f"\n{Blue}[+] Detected CTRL + C .... Now halting the program{Reset}")
    print(f"\n{Green}[+] A total of {mails_counter} emails were hunted down.{Reset}")
