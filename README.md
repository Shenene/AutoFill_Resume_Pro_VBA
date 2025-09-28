# AutoFill Resume Pro — Excel VBA Prototype

This repository contains the **original Excel VBA prototype** of AutoFill Resume Pro.  
It includes the chatbot userform and automated generators for Resume, Cover Letter, and References.  
This version was later rebuilt as a standalone **C# WinForms application** with an installer.

---

## Features

- **Dashboard** for entering personal details once, re-used across Resume, Cover Letter, and References.
- Step-by-step forms for:
  - **Professional Information**
  - **Skills**
  - **Work Experience**
  - **Education**
- Automated **A4 / US Letter** format options.
- Built-in **Preview** and **Export to PDF**.
- Early **Chatbot prototype** powered by a custom FAQ dataset.
- **Progressive Disclosure** — forms are revealed step by step, reducing cognitive load and guiding the user through Resume, Cover Letter, and References.
- **Progress bar navigation** for Resume, Cover Letter, and References.

---

## Screenshots

<details>
<summary>Click to expand screenshots</summary>

| Dashboard | Resume Size | Professional Info |
|-----------|-------------|-------------------|
| ![Dashboard](docs/screenshots/01_Dashboard.png) | ![Select Resume Size](docs/screenshots/02_Select_Resume_Size.png) | ![Professional Info](docs/screenshots/03_Professional_Info.png) |

| Skills | Work Experience | Resume Preview | Resume Customizable |
|--------|----------------|----------------|--------------------|
| ![Skills](docs/screenshots/04_Skills.png) | ![Work Experience](docs/screenshots/05_Work_Experience.png) | ![A4 Resume](docs/screenshots/06_A4_Resume.png) | ![A4 Resume Customizable](docs/screenshots/06_A4_Resume_Customizable.png) |

| Cover Letter Size | Cover Letter Details | Cover Letter Preview | Reference Letter Size |
|-------------------|----------------------|----------------------|-----------------------|
| ![Cover Letter Size](docs/screenshots/07_Select_CoverLetter_Size.png) | ![Cover Letter Details](docs/screenshots/08_Cover_Letter_Details.png) | ![A4 Cover Letter](docs/screenshots/09_A4_CoverLetter.png) | ![Reference Letter Size](docs/screenshots/10_Select_ReferenceLetter_Size.png) |

| Reference Letter Info | Reference Letter Preview |
|-----------------------|--------------------------|
| ![Reference Letter Info](docs/screenshots/11_ReferenceLetter_Info.png) | ![Reference Letter](docs/screenshots/12_ReferenceLetter.png) |

</details>

---

## Planning & Concept (Process)

Selected planning screenshots are included in `docs/process/`:
- **Flow Concept** — early structure from Dashboard → Resume → Cover Letter → References  
- **Future Upgrades / Notes** — ideas and working notes for improvements  
- **Progress Bar Designs** — iteration of step indicators for Resume, Cover Letter, and References  

---

## Related Projects

- **C# WinForms Version (Production App):** [AutoFill Resume Pro (C#)](https://github.com/Shenene/AutoFill_Resume_Pro)  
  *(with installer, SmartScreen note, and full tutorial videos)*

- **YouTube Playlists:**  
  - [AutoFill Resume Pro](https://www.youtube.com/playlist?list=PL9KTnImZJu24w4pGnBGRlcXvzbWBXYU1A)  
  - [Prototypes & Experiments](https://www.youtube.com/playlist?list=PL9KTnImZJu25SXQymIJSeKFa0inM9V112)  
    *(includes demo, install guide, walkthrough, and chatbot prototype video)*

---

## Privacy

- This prototype runs **locally only** within Excel.  
- No data is uploaded, shared, or stored externally.  
- The repository provides exported code for **reference and portfolio purposes only**.

---

## License

This project is provided for **personal learning and portfolio reference only**.  
- You may browse the code and use it to understand how the prototype was built.  
- You may generate your own personal documents with the code if you re-import it into Excel.  
- **No resale, redistribution, or commercial use is permitted.**  
- You may not repackage, sell, or publish this code as your own work.

See [LICENSE.md](LICENSE.md) for full details.
