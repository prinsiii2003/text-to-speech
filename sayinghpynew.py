from win32com.client import Dispatch
def speak(str):
    speak=Dispatch("SAPI.SpVoice")
    speak.speak(str)
if __name__ == '__main__':
    with open("allhappy.txt",encoding="utf-8") as  f:
        for line in f.readlines():

            speak(line.strip())

