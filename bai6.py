from pygments.formatters.html import webify
from selenium import webdriver
from selenium.webdriver.common.by import By
import time
import pandas as pd
import re

###########################################################
# I. Tại nơi chưa links và Tạo dataframe rỗng
all_links = []
d = pd.DataFrame({'name': [], 'birth': [], 'death': [], 'nationality': []})
############################################################
# II. Lấy ra tất cả các đường dẫn để truy cập các painters
# Khởi tạo Webdriver
driver = webdriver.Chrome()

for i in range(70, 71): # Lặp từ 'F' (70) đến 'G' (71) trong bảng mã ASCII
    url = "https://en.wikipedia.org/wiki/List_of_painters_by_name_beginning_with_%" + chr(i) + "%22"
    try:
        # Mở trang
        driver.get(url)
        
        # Đợi một chút để trang tải
        time.sleep(3)
        
        # Lấy ra tất cả các thẻ ul (unordered list)
        ul_tags = driver.find_elements(By.TAG_NAME, "ul")
        print(len(ul_tags)) # In ra số lượng thẻ ul
        
        # Chọn thẻ ul thứ 21 (list start with index=0) - Thẻ này thường chứa danh sách họa sĩ
        ul_painters = ul_tags[20]
        
        # Lấy ra tất cả các thẻ <li> thuộc ul_painters
        li_tags = ul_painters.find_elements(By.TAG_NAME, "li")
        
        # Tạo danh sách các url, lấy thuộc tính href từ thẻ <a> bên trong thẻ <li>
        links = [tag.find_element(By.TAG_NAME, "a").get_attribute("href") for tag in li_tags]
        for x in links:
            all_links.append(x)
            
    except:
        print("Error!")

# Đóng webdriver
driver.quit()
############################################################
# III. Lấy thông tin của từng họa sĩ
count = 0

for link in all_links:
    if (count > 3): # Giới hạn 4 họa sĩ đầu tiên để thử nghiệm (count=0, 1, 2, 3)
        break
    
    count = count + 1
    
    print(link)
    
    try:
        # Khai báo lại driver (Chỉ cần 1 lần trước vòng lặp)
        # driver = webdriver.Chrome() 
        # Mở trang
        url = link
        driver.get(url)

        # Đợi 2 giây
        time.sleep(2)

        # Lấy tên họa sĩ
        try:
            name = driver.find_element(By.TAG_NAME, "h1").text
        except:
            name = ""
        
        # Lấy ngày sinh
        try:
            birth_element = driver.find_element(By.XPATH, "//th[text()='Born']/following-sibling::td")
            birth = birth_element.text
            # Regex tìm kiếm ngày tháng năm (ví dụ: 12 May 1863)
            birth = re.findall(r'[0-9]{1,2}\s+[A-Za-z]+\s+[0-9]{4}', birth)[0] 
        except:
            birth = ""

        try:
            death_element = driver.find_element(By.XPATH, "//th[text()='Died']/following-sibling::td")
            death = death_element.text
            death = re.findall(r'[0-9]{1,2}\s+[A-Za-z]+\s+[0-9]{4}', death)[0]
        except:
            death = ""
        # Lay ngay mat
        try:
            nationality_element = driver.find_element(By.XPATH, "//th[text()='Nationality']/following-sibling::td")
            nationality = nationality_element.text
        except:
            nationality = ""

        # Tao dictionary thong tin cua hoa si
        painter = {'name' : name, 'birth': birth, 'death': death, 'nationality':nationality}

        # Chuyen doi dictionary thanh DataFrame
        painter_df = pd.DataFrame([painter])

        # Them thong tin vao DF chinh
        d = pd.concat([d, painter_df], ignore_index=True)

        # Dong web driver
        driver.quit()
    except:
        pass


# IV. In thong tin
print(d)
# determining the name of the file
file_name = 'Painters.xlsx'

# saving the excel
d.to_excel(file_name)
print('DataFrame is written to Excel File successfully.')