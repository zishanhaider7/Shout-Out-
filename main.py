import win32com.client

speaker = win32com.client.Dispatch("SAPI.SpVoice")

players=["jonathan","admino","spower","jelly"]

for player in players:
    speaker.speak(f"lets welcome the greatest player {player}")