⚠️ **NOTE**: The provided code and the Excel add-in only works on Windows. ⚠️
<br/><br/>
# !!! NEWS !!! AI Companion: GPT-3.5 Turbo inside Excel 🤯🚀
After creating the video, I realized it would be an excellent idea to make this feature more accessible. As a result, I included the AI Companion feature in the free version of the MyToolBelt add-in. The AI Companion leverages the even more powerful GPT-3.5 Turbo model, making it easier than ever to integrate cutting-edge AI technology directly into your spreadsheets.

## 🔥 **Experience the AI Companion now: [MyToolBelt Add-in](https://pythonandvba.com/mytoolbelt)** 🔥

![AI Companion Demo](assets/ai_companion.png)

## 🎥 **Full Explanation video**:
[![YouTube Video](https://img.youtube.com/vi/fvGMq4Vy5Bk/0.jpg)](https://youtu.be/fvGMq4Vy5Bk)

## ChatGPT right INSIDE Excel 🤯
In this repo, you'll find the VBA code from the YouTube video, which demonstrates how to integrate the GPT-3 model into Microsoft Excel using custom VBA code.

> **Updated November 2026:** The video uses the `text-davinci-003` model and the `completions` endpoint. OpenAI shut both down in January 2024, so the old code only returns an error now. `mChatGPT.bas` now calls the Chat Completions endpoint (`https://api.openai.com/v1/chat/completions`) with the `gpt-6-luna` model. The model name is the `MODEL` constant at the top of the module, so you can change it later ([list of current models](https://developers.openai.com/api/docs/models)). The old `TEMPERATURE` setting was replaced by `REASONING_EFFORT`, because current GPT models do not accept a temperature together with reasoning.
>
> If the macro in `Demo_ChatGPT.xlsm` still shows `text-davinci-003` in the VBA editor, delete that module and import the updated `mChatGPT.bas` (VBA editor > File > Import File...).

### Demo
<img src="Demo_ChatGPT.gif" width="400" alt="Demo ChatGPT">

### Video Tutorial
[![YouTube Video](https://img.youtube.com/vi/-3otazH5crw/0.jpg)](https://youtu.be/-3otazH5crw)

## Common Issues and Solutions

### I received an error message regarding an OpenAI request failure with a 401 status code, stating that my API key is incorrect. What should I do? 
![Invalid API Key Error](assets/invalid_api_key.png)

If you encounter a 401 error message indicating an incorrect API key, please follow these steps:

1. Double-check your OpenAI API key: Make sure you have entered the correct API key in the MyToolBelt add-in settings. You can find your API key by logging into your OpenAI account at https://platform.openai.com/account/api-keys
2. Ensure there are no extra spaces or characters: When copying and pasting your API key, make sure you haven’t accidentally included any extra spaces or characters, as this can cause the key to be recognized as invalid.
3. Verify your OpenAI API plan: Ensure that your OpenAI API plan is active and supports the features you are trying to access with the AI Companion.

### I received an error message regarding an OpenAI request failure with a 429 status code, stating that I exceeded my current quota. I'm using the free credits I received when signing up. What should I do?
![Exceed Current Quota Error](assets/exceed_current_quota.png)

If you encounter a 429 error message indicating that you have exceeded your current quota while using the free credits provided upon signing up, please follow these steps:

1. Check your OpenAI API usage: Log into your OpenAI account at https://platform.openai.com/account/api-keys and review your API usage to determine if you have indeed exceeded your allotted quota for the current billing period.
2. Add your billing details: If you have used up your free credits, you will need to add your billing details to your OpenAI account in order to continue using the AI Companion. To do so, visit https://platform.openai.com/billing and enter the required information.

## Learn Excel Automation with Python
If this repo helped you, my [Excel Automation Course](https://pythonandvba.com/excel-automation-course/) teaches the full workflow from zero: Python for Excel users, xlwings, pandas and real projects.

Also check out my other [tools and templates](https://pythonandvba.com/solutions).

## Connect with Me
- **YouTube:** [CodingIsFun](https://youtube.com/c/CodingIsFun)
- **Website:** [PythonAndVBA](https://pythonandvba.com)
- **LinkedIn:** [Sven Bosau](https://www.linkedin.com/in/sven-bosau/)
- **Contact:** [Get in Touch](https://pythonandvba.com/contact)
## Support
If you find this project helpful, consider buying me a coffee. 

[![ko-fi](https://ko-fi.com/img/githubbutton_sm.svg)](https://pythonandvba.com/coffee-donation)
