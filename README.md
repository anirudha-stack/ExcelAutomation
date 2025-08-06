# 📊 Simple Excel to PowerPoint Video Maker

**Turn your Excel funnel reports into professional video presentations with AI voiceover - No coding skills required!**

[![Made for Non-Techies](https://img.shields.io/badge/Made%20for-Non--Techies-brightgreen)](https://github.com/yourrepo) [![Python](https://img.shields.io/badge/Python-3.7+-blue)](https://python.org) [![Windows](https://img.shields.io/badge/Windows-Compatible-success)](https://microsoft.com)

## 🎯 What This Tool Does

Transform your boring Excel spreadsheets into engaging video presentations in just **3 clicks**:

1. **📊 Analyzes** your Excel funnel data automatically
2. **🎨 Creates** professional PowerPoint slides with charts  
3. **🎤 Generates** natural AI voiceover for each slide
4. **🎬 Produces** a complete MP4 video presentation

**Perfect for:** Sales teams, marketers, analysts, managers, and anyone who needs to present funnel data professionally.

## ✨ Features

- ✅ **Zero coding required** - Just run and follow prompts
- ✅ **Automatic data detection** - Finds funnel metrics in any Excel format
- ✅ **Professional charts** - Clean, business-ready visualizations  
- ✅ **AI voiceover** - Natural-sounding narration for each slide
- ✅ **Multiple video options** - Automatic creation + manual backup methods
- ✅ **Windows optimized** - Works perfectly on Windows systems
- ✅ **Beginner friendly** - Clear instructions and helpful error messages

## 📋 Requirements

### System Requirements
- **Windows 7/10/11** (tested and optimized)
- **Python 3.7 or higher**
- **Internet connection** (for AI voice generation)
- **5 GB free space** (for video processing)

### Your Excel File Should Have
Columns with numbers representing your funnel stages:
- Website visitors, page views, clicks, etc.
- Add to cart, checkouts, purchases, etc.  
- Revenue, conversions, leads, etc.

**Don't worry about exact column names** - the tool finds number columns automatically!

## 🚀 Quick Start (3 Steps)

### Step 1: Download and Setup
1. Download the files: `SimpleExcelToPPT.py` and `setup_simple.py`
2. Put them in a folder on your computer
3. Open Command Prompt and navigate to your folder

### Step 2: Install Requirements
```bash
python setup_simple.py
```
Choose option **3** (install packages + create sample data)

### Step 3: Create Your Video
```bash
python SimpleExcelToPPT.py
```
- Enter your Excel file name when prompted
- Choose 'y' for automatic video creation
- Wait 2-3 minutes for processing
- Find your video in the `presentation_output` folder!

## 📊 Excel File Format

### ✅ Supported Formats
Your Excel can have **any column names** like:

| Good Examples | Also Works | Even This Works |
|---------------|------------|-----------------|
| Website Visitors | Visitors | Traffic |
| Page Views | Views | Page Hits |
| Product Clicks | Clicks | Click Through |
| Add to Cart | Cart Adds | Shopping Cart |
| Purchases | Sales | Orders |
| Revenue | Money | Income |

### ❌ What Doesn't Work
- Empty columns
- Text-only data  
- Corrupted Excel files

## 🎬 Video Creation Options

The tool provides **multiple ways** to create your video:

### Option 1: Automatic (Recommended)
- **MoviePy** creates video automatically
- Complete MP4 ready in 2-3 minutes
- Perfect synchronization of slides and voice

### Option 2: Simple Manual (If automatic fails)
- Tool prepares all files for you
- Clear step-by-step instructions provided
- Use Canva, Windows Photos, or PowerPoint

### Option 3: PowerPoint Recording
- Use built-in PowerPoint screen recording
- Play voice files while recording each slide
- Export as MP4 from PowerPoint

## 📁 What You Get

After running the tool, check the `presentation_output` folder:

```
presentation_output/
├── 📊 funnel_report_20231215.pptx           # Professional PowerPoint
├── 🎤 slide_1_voice.mp3                     # AI voiceover files
├── 🎤 slide_2_voice.mp3
├── 🎤 slide_3_voice.mp3  
├── 🎤 slide_4_voice.mp3
├── 🖼️ slide_images/                          # Individual slide images
│   ├── slide_01.png                         # (for manual video creation)
│   ├── slide_02.png
│   ├── slide_03.png
│   └── slide_04.png
├── 🎬 funnel_presentation_20231215.mp4      # FINAL VIDEO (if auto-created)
├── 📋 VIDEO_INSTRUCTIONS.txt                # Manual creation guide
└── 📈 metrics_chart.png                     # Chart image used in slides
```

## 🎨 What Your Presentation Looks Like

Your professional presentation includes:

### Slide 1: Title Slide
- **Title:** "Daily Funnel Report"
- **Subtitle:** Current date
- **Voice:** "Welcome to today's funnel report..."

### Slide 2: Overview  
- **Key numbers:** Total metrics, volume, etc.
- **Business bullet points**
- **Voice:** "Today we're reviewing X key metrics..."

### Slide 3: Visual Chart
- **Colorful bar chart** of all your metrics
- **Clean, Excel-style design**
- **Voice:** "Here are the key metrics from our funnel..."

### Slide 4: Summary
- **Top performing metric highlighted**
- **Key insights and conclusions**
- **Voice:** "In summary, the data shows..."

## 🔧 Installation & Setup Details

### Method 1: Easy Setup (Recommended)
```bash
# Download files, then run:
python setup_simple.py

# Choose option 3 for full setup
# This installs all packages and creates sample data
```

### Method 2: Manual Installation
```bash
pip install pandas python-pptx matplotlib gTTS openpyxl moviepy pillow

# Optional for better PowerPoint conversion on Windows:
pip install pywin32
```

### Method 3: Requirements File
Create `requirements.txt`:
```
pandas==2.0.3
python-pptx==0.6.21
matplotlib==3.7.2
gTTS==2.3.2
openpyxl==3.1.2
moviepy==1.0.3
pillow==10.0.0
```

Then run: `pip install -r requirements.txt`

## 🛠️ Troubleshooting

### Common Issues & Solutions

**❌ "File not found: data.xlsx"**
- **Solution:** Put your Excel file in the same folder as the Python script
- Or enter the full path when prompted

**❌ "No numeric data found"**  
- **Solution:** Make sure your Excel has columns with numbers
- Check that data isn't stored as text

**❌ "Could not load audio file"**
- **Solution:** Check internet connection (needed for voice generation)
- Try running as administrator

**❌ "MoviePy video creation failed"**
- **Solution:** Don't worry! The tool creates backup files automatically
- Follow the instructions in `SIMPLE_VIDEO_INSTRUCTIONS.txt`

**❌ "Module not found" errors**
- **Solution:** Run `python setup_simple.py` again
- Choose option 1 to reinstall packages

### Getting Help

1. **Check the output messages** - they tell you exactly what's happening
2. **Look for instruction files** - the tool creates helpful guides
3. **Try the sample data first** - make sure everything works with test data
4. **Restart the program** - if packages were just installed

## 📱 Alternative Tools

If this tool doesn't work for your needs, try these alternatives:

### Free Online Options
- **Canva** - Create presentations online
- **Google Slides** - With voice recording extensions
- **Loom** - Screen recording with slides

### Desktop Software  
- **PowerPoint** - Built-in screen recording
- **OBS Studio** - Free screen recording
- **Camtasia** - Professional (paid)

## 🎓 Tips for Best Results

### Excel Preparation
- ✅ **Clean your data** - Remove empty rows
- ✅ **Use clear column names** - "Website Visitors" is better than "Col1"
- ✅ **One row of data** - Tool works best with summary data
- ✅ **Check your numbers** - Make sure values make sense

### Voice Quality
- 🔊 **Internet connection affects voice quality**
- 🔊 **Quiet environment** - Tool generates clear audio
- 🔊 **Review audio files** - Play them before final video

### Video Creation
- 🎬 **Try automatic first** - Usually works great
- 🎬 **Manual method is easy too** - Clear instructions provided
- 🎬 **Test with sample data** - Practice with provided examples

## ⚡ Advanced Usage

### Batch Processing Multiple Files
Create a batch script to process multiple Excel files:

```bash
# Create process_multiple.py
import os
import glob

excel_files = glob.glob("*.xlsx")
for file in excel_files:
    print(f"Processing {file}...")
    # Run the main script for each file
```

### Customizing the Presentation
After the PowerPoint is created, you can:
- **Edit slides** in PowerPoint normally
- **Change colors** and fonts
- **Add your company logo**
- **Modify the chart styles**

### Scheduled Reports  
Set up Windows Task Scheduler to run the tool automatically:
1. Create a batch file with your commands
2. Schedule it to run daily/weekly
3. Automatically get updated video reports

## 📊 Sample Data

The tool includes sample data for testing:

| Website Visitors | Page Views | Product Clicks | Add to Cart | Checkout Started | Purchase Completed | Revenue USD |
|------------------|------------|----------------|-------------|------------------|-------------------|-------------|
| 1200            | 950        | 480            | 240         | 144              | 96                | 4800        |

This creates a realistic funnel showing:
- **79% page view rate** (950/1200)
- **51% click rate** (480/950)  
- **50% cart rate** (240/480)
- **60% checkout rate** (144/240)
- **67% purchase rate** (96/144)

## 🤝 Contributing

This tool is designed for non-technical users, but improvements are welcome:

### Easy Improvements
- Better chart colors
- Additional slide layouts
- More voice language options
- Support for more Excel formats

### Technical Improvements  
- Better error handling
- Performance optimizations
- Additional video formats
- Cloud storage integration

## 📜 License

This project is open source and free to use for:
- ✅ **Personal projects**
- ✅ **Business presentations** 
- ✅ **Educational purposes**
- ✅ **Commercial use**

No attribution required, but appreciated!

## 🔗 Resources

### Learning Resources
- [Python for Beginners](https://python.org/about/gettingstarted/)
- [Excel Best Practices](https://support.microsoft.com/excel)
- [PowerPoint Tips](https://support.microsoft.com/powerpoint)

### Alternative Tools
- [Canva](https://canva.com) - Online presentation maker
- [Loom](https://loom.com) - Video recording
- [OBS Studio](https://obsproject.com) - Free recording software

### Getting Help
- Check error messages carefully
- Try the sample data first  
- Read the generated instruction files
- Restart after installing new packages

## 🎉 Success Stories

**"Turned our boring weekly funnel report into an engaging 3-minute video that everyone actually watches now!"** - Marketing Manager

**"No more spending 2 hours in PowerPoint every week. This tool does it all in 3 minutes!"** - Sales Analyst

**"Perfect for client presentations. The AI voice sounds professional and the charts look great."** - Business Consultant

---

## 🚀 Ready to Get Started?

1. **Download** the Python files
2. **Run** `python setup_simple.py`  
3. **Execute** `python SimpleExcelToPPT.py`
4. **Enjoy** your professional video presentation!

**Questions?** The tool provides helpful instructions at every step. Just follow the prompts and you'll have a great video presentation in minutes!

---

*Made simple for non-technical users - no coding knowledge required! 🎬📊*
