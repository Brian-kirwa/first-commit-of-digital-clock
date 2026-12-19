from tkinter import *
from tkinter import colorchooser
#tkinter gui function to choose color
def click_me():
    color=colorchooser.askcolor()
    print(color)
#create and display gui window page 
window=Tk()

window.title("My first Gui project")
window.geometry("500x500")
button=Button(window,text="Click me",bg="blue",fg="white",command=click_me)
button.pack()

window.mainloop()