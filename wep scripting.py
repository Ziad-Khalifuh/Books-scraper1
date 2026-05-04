from urllib.parse import urljoin
import csv
import requests
from bs4 import BeautifulSoup as b
from openpyxl import Workbook
url=("https://books.toscrape.com/")
f=Workbook()
af=f.active
af.append(["NAME","RANK","IMGE","PRICE"])
while url:
 r=requests.get(url)
 soup=b(r.text,"html.parser")
 books=soup.find_all("article","product_pod")
 for x in books:
     nam=x.find('h3').find("a")["title"]
     parce=x.find("p","price_color").text
     rank=x.find("p","star-rating")['class'][1]
     img=x.find("img")["src"]        
     full_img="https://books.toscrape.com/"+img
     af.append([nam,rank,full_img,parce])
    
      # print(f" the name= {nam} \nthe rank= {rank}\n img---->{"https://books.toscrape.com/"+img}")
# التنقل
 next=soup.find("li",class_="next")
 if next:
   n=next.find("a")["href"]
   url = urljoin(url, n)
   
 else:
    print("none")
    break
    
# اضافة الي ملف اكسل


f.save("books.xlsx")
print("Done")