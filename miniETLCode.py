import csv
import json

with open(r'D:\Python App\sample_people.csv', 'r') as file:
    reader = csv.DictReader(file)
    adulta = []
    for row in reader:
        if int(row["age"]) >= 18:
            adulta.append(row)

with open(r'D:\Python App\adults.csv', 'w', newline='') as file:
    fieldnames = ["name", "age", "city"]
    writer = csv.DictWriter(file, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(adulta)

with open(r'D:\Python App\adults.csv', 'r') as file:
    reader = csv.DictReader(file)
    data = [row for row in reader]
with open(r'D:\Python App\adults.json', 'w') as file:
    json.dump(data, file, indent=4)

with open(r'D:\Python App\adults.json', 'r') as file:
    data = json.load(file)

    for record in data:
        print(record['name'], record['age'], record['city'])

    names = [record['name'] for record in data]
    print(f"Names: {names}")
    
    
    ages = max(int (record['age']) for record in data)
    print(f"Maximum age: {ages}")

#print("Adult data has been written to adults.csv")
print("Adult data has been written to adults.json")
print(f"Adult data: {len(data)} records")