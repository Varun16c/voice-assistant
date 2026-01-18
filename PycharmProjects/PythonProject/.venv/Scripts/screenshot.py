import pyautogui
import pyperclip
# Take a screenshot
screenshot = pyautogui.screenshot()

# Save the screenshot as an image file
screenshot.save("screenshot.png")

print("Screenshot taken and saved as screenshot.png")


screenshot = pyautogui.screenshot()
screenshot.show()  # Opens the screenshot
