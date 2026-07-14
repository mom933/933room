from DrissionPage import ChromiumPage
import time

print('正在打开浏览器...')
page = ChromiumPage()
page.get('https://data.eastmoney.com/xg/xg/')
print('等待页面加载...')
time.sleep(8)
print('滚动页面...')
page.scroll.to_bottom()
time.sleep(3)
print('获取页面源代码...')
html = page.html
print('保存到文件...')
with open('page_source.html', 'w', encoding='utf-8') as f:
    f.write(html)
print('✅ 页面源码已保存到 page_source.html')
page.quit()
print('浏览器已关闭')
