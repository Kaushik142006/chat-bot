
import json
import regex as re
import win32com.client as wincl
import speech_recognition as sr
print("Hi, how can I help you?")
mod = input("Enter 't' to chat or 'ai' to speak: ")
# ---------------- TEXT CHATBOT ----------------
if mod == "t":
    print("Now you are talking to a chatbot.")
    while True:
        try:
            q = input("Enter your query (or type 'e' to quit): ")
            if not q:
                raise ValueError("Input cannot be empty.")
            if q.lower() == "e":
                print("Goodbye!")
                break

            elif re.search(r"\brefund\b", q, re.IGNORECASE):
                response = "Please fill the form:"
                print(response)
                with open("data.json", "a") as f:
                    f.write(json.dumps({
                        "mode": "text",
                        "issue": q,
                        "response": response
                    }) + "\n")

            elif re.search(r"\bdelivery\b", q, re.IGNORECASE):
                response = "Will be sent to your SMS shortly."
                print(response)
                with open("data.json", "a") as f:
                    f.write(json.dumps({
                        "mode": "text",
                        "issue": q,
                        "response": response
                    }) + "\n")

            elif re.search(r"\bmoney back\b", q, re.IGNORECASE):
                response = "Please fill the form:"
                print(response)
                with open("data.json", "a") as f:
                    f.write(json.dumps({
                        "mode": "text",
                        "issue": q,
                        "response": response
                    }) + "\n")

            elif re.search(r"\b(refund|price|support|delivery)\b", q, re.IGNORECASE):
                response = "nono"
                print(response)
                with open("data.json", "a") as f:
                    f.write(json.dumps({
                        "mode": "text",
                        "issue": q,
                        "response": response
                    }) + "\n")

            else:
                response = "Sorry, I didn't understand. Can you rephrase?"
                print(response)
                with open("data.json", "a") as f:
                    f.write(json.dumps({
                        "mode": "text",
                        "issue": q,
                        "response": response
                    }) + "\n")

        except Exception as e:
            print("Invalid query. Error:", e)

# ---------------- VOICE CHATBOT ----------------
elif mod == "ai":
    try:
        spk = wincl.Dispatch("SAPI.SpVoice")
        vcs = spk.GetVoices()
        speaker_number = 0
        spk.Voice = vcs.Item(speaker_number)
        spk.Volume = 100
        spk.Speak("Now you are talking to the AI bot.")
        spk.Speak("Please tell your issue or problem.")
        while True:
            r = sr.Recognizer()
            with sr.Microphone() as source:
                print("Listening...")
                audio_text = r.listen(source)
                print("Time over, thank you.")
            try:
                text = r.recognize_google(audio_text)
                print("You said:", text)
                response = "Okay, the problem is " + text
                spk.Speak(response)

                if re.search(r"\brefund\b", text, re.IGNORECASE):
                    reply = "Please fill the form sent to your sms."
                    spk.Speak(reply)
                    with open("data.json",'a') as f:
                        f.write(json.dumps({
                            "mode":"ai",
                            "issue":text,
                            "response":reply
                        })+ "\n")
                elif re.search(r"\bdelivery\b", text, re.IGNORECASE):
                    reply = "It will be sent to your SMS shortly."
                    spk.Speak(reply)
                    with open("data.json",'a') as f:
                        f.write(json.dumps({
                            "mode":"ai",
                            "issue":text,
                            "response":reply
                        })+ "\n")                    
                elif re.search(r"\bmoney back\b", text, re.IGNORECASE):
                    reply = "Please fill the form sent to your sms."
                    spk.Speak(reply)
                    with open("data.json",'a') as f:
                        f.write(json.dumps({
                            "mode":"ai",
                            "issue":text,
                            "response":reply
                        })+ "\n")                    
                elif re.search(r"\b(refund|price|delivery)\b", text, re.IGNORECASE):
                    reply = "please tell me the issue is refund or price or delivery"
                    spk.Speak(reply)
                    with open("data.json",'a') as f:
                        f.write(json.dumps({
                            "mode":"ai",
                            "issue":text,
                            "response":reply
                        })+ "\n") 
                elif re.search(r"\b(exit|quit|y)\b", text, re.IGNORECASE):
                    break                  
                else:
                    reply = "Sorry, I didn't understand. Can you say it again?"
                    spk.Speak(reply)
                    with open("data.json",'a') as f:
                        f.write(json.dumps({
                            "mode":"ai",
                            "issue":text,
                            "response":reply
                        })+ "\n")   
                spk.Speak("Please tell your issue if any other.")                 
            except:
                reply="Sorry, I did not get that."
                print("Sorry, I did not get that.")
                spk.Speak("Sorry, I did not get that.")
                with open("data.json",'a') as f:
                    f.write(json.dumps({
                        "mode":"ai",
                        "issue":text,
                        "response":reply
                    })+ "\n")                
    except Exception as err:
        print("Voice mode error:", err)

# ---------------- INVALID MODE ----------------
else:
    print("Invalid mode selected. Please type 't' or 'ai'.")
