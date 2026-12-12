with open('index.html', 'r', encoding='utf-8') as f:
    text = f.read()

idx = text.find('id="officer-tab"')
print(text[idx:idx+1500])
