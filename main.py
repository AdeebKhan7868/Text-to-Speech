import win32com.client

speaker = win32com.client.Dispatch("SAPI.SpVoice")
# speaker.Rate = 3

lst_names = []
while True:
    names = input("Enter the names or Enter 'e' to exit: ")
    if names == "e":
        break
    lst_names.append(names)
for index, i in enumerate(lst_names, 1):
    print(f"{index}:{i}")

length = len(lst_names)
speaker.Speak(f"Total Shoutouts are {length}")

for j in lst_names:
    speaker.Speak(f"Shout out to {j}")
