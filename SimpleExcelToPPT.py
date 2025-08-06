# Simple Excel to PowerPoint Video Maker
# Made to be beginner-friendly and look like non-tech work

import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
import matplotlib.pyplot as plt
from gtts import gTTS
import os
from datetime import datetime
import json
import subprocess
import sys
from PIL import Image
import tempfile

# Try to import moviepy for video creation
try:
    from moviepy.editor import ImageSequenceClip, AudioFileClip, concatenate_videoclips
    HAS_MOVIEPY = True
except ImportError:
    HAS_MOVIEPY = False

class SimpleExcelToPPT:
    """
    A simple class to convert Excel reports to PowerPoint with voice
    """
    
    def __init__(self):
        # Create folder for our outputs
        if not os.path.exists('presentation_output'):
            os.makedirs('presentation_output')
        
        self.output_folder = 'presentation_output'
        print("Ready to create your presentation!")
    
    def read_excel_file(self, excel_path):
        """
        Read the Excel file and get basic info about it
        """
        print("Reading your Excel file...")
        
        try:
            # Read the Excel file
            df = pd.read_excel(excel_path)
            print(f"Found {len(df)} rows of data")
            print(f"Found these columns: {', '.join(df.columns)}")
            
            return df
        except Exception as e:
            print(f"Error reading Excel file: {e}")
    def create_simple_video_with_ffmpeg(self, image_paths, voice_files):
        """
        Create video using ffmpeg directly (simpler approach)
        """
        print("Creating video using simple method...")
        
        try:
            # Create a temporary text file with image and duration info
            video_dir = os.path.abspath(os.path.join(self.output_folder, "temp_video"))
            if not os.path.exists(video_dir):
                os.makedirs(video_dir)
            
            # Copy images to temp directory with sequential names
            temp_images = []
            durations = []
            
            for i, img_path in enumerate(image_paths):
                if not os.path.exists(img_path):
                    print(f"Skipping missing image: {img_path}")
                    continue
                    
                # Copy image with simple name
                temp_img = os.path.join(video_dir, f"img_{i:03d}.png")
                import shutil
                shutil.copy2(img_path, temp_img)
                temp_images.append(temp_img)
                
                # Calculate duration from audio
                duration = 5.0  # Default
                if i < len(voice_files) and voice_files[i] and os.path.exists(voice_files[i]):
                    try:
                        # Try to get audio duration
                        import wave
                        import contextlib
                        
                        # For MP3 files, we'll use a simple estimation
                        import os
                        file_size = os.path.getsize(voice_files[i])
                        # Rough estimation: 1MB ≈ 60 seconds for voice
                        duration = max(file_size / (1024 * 1024 / 60), 3.0)
                        duration = min(duration, 15.0)  # Cap at 15 seconds
                    except:
                        duration = 5.0
                
                durations.append(duration)
            
            if not temp_images:
                print("No valid images for video creation")
                return None
            
            print(f"Prepared {len(temp_images)} images for video")
            
            # Create a simple slideshow using basic file operations
            video_filename = f"funnel_presentation_{datetime.now().strftime('%Y%m%d_%H%M%S')}.mp4"
            video_path = os.path.abspath(os.path.join(self.output_folder, video_filename))
            
            # Create instructions for manual video creation with exact files
            instructions = f"""
SIMPLE VIDEO CREATION INSTRUCTIONS:

Your slide images are ready in: {video_dir}

METHOD 1 - Use Online Video Maker (Easiest):
1. Go to canva.com or kapwing.com
2. Create a new video presentation
3. Upload these images in order:
{chr(10).join(f'   - {os.path.basename(img)}' for img in temp_images)}
4. Add these voice files:
{chr(10).join(f'   - Slide {i+1}: {os.path.basename(voice_files[i]) if i < len(voice_files) and voice_files[i] else "No audio"}' for i in range(len(temp_images)))}
5. Set each slide duration to about {sum(durations)/len(durations):.1f} seconds
6. Export as MP4

METHOD 2 - Use Windows Photos App:
1. Open Windows Photos app
2. Click "Create" > "Video project"
3. Add your images in order
4. Add voice files to each slide
5. Export the video

METHOD 3 - Use PowerPoint:
1. Open PowerPoint
2. Insert > Photo Album > New Photo Album
3. Add all images
4. Record slide show with voice files
5. Export as MP4

All files are in: {self.output_folder}
            """
            
            instructions_file = os.path.join(self.output_folder, "SIMPLE_VIDEO_INSTRUCTIONS.txt")
            with open(instructions_file, 'w', encoding='utf-8') as f:
                f.write(instructions)
            
            print(f"Video creation instructions saved: {instructions_file}")
            print("Check 'SIMPLE_VIDEO_INSTRUCTIONS.txt' for easy video creation!")
            
            return video_dir
            
        except Exception as e:
            print(f"Error in simple video creation: {e}")
            return None
    
    def analyze_data(self, df):
        """
        Simple analysis of the funnel data
        """
        print("Analyzing your data...")
        
        # Find number columns (these are usually our metrics)
        number_columns = []
        for col in df.columns:
            if df[col].dtype in ['int64', 'float64']:
                if df[col].sum() > 0:  # Only columns with actual data
                    number_columns.append(col)
        
        # Create simple summary
        summary = {}
        for col in number_columns:
            total = df[col].sum()
            average = df[col].mean()
            summary[col] = {
                'total': int(total),
                'average': round(average, 1)
            }
        
        print(f"Analyzed {len(number_columns)} metrics")
        return summary
    
    def create_simple_chart(self, data, title, filename):
        """
        Create a simple bar chart
        """
        # Simple styling - like what a non-tech person might make
        plt.figure(figsize=(10, 6))
        
        # Get the data
        categories = list(data.keys())
        values = [data[cat]['total'] for cat in categories]
        
        # Create bar chart with basic colors
        colors = ['#FF6B6B', '#4ECDC4', '#45B7D1', '#96CEB4', '#FFEAA7', '#DDA0DD']
        bars = plt.bar(categories, values, color=colors[:len(categories)])
        
        # Simple formatting
        plt.title(title, fontsize=16, fontweight='bold', pad=20)
        plt.ylabel('Count', fontsize=12)
        
        # Add value labels on bars (like Excel would do)
        for bar, value in zip(bars, values):
            height = bar.get_height()
            plt.text(bar.get_x() + bar.get_width()/2., height + height*0.01,
                    f'{value:,}', ha='center', va='bottom', fontsize=10)
        
        # Rotate x-labels if they're long
        plt.xticks(rotation=45, ha='right')
        plt.tight_layout()
        
        # Save the chart
        chart_path = os.path.join(self.output_folder, filename)
        plt.savefig(chart_path, dpi=150, bbox_inches='tight')
        plt.close()
        
        return chart_path
    
    def create_presentation(self, data_summary):
        """
        Create a simple PowerPoint presentation
        """
        print("Creating PowerPoint presentation...")
        
        # Create presentation
        prs = Presentation()
        
        # Slide 1: Title slide
        title_slide = prs.slides.add_slide(prs.slide_layouts[0])
        title = title_slide.shapes.title
        subtitle = title_slide.placeholders[1]
        
        title.text = "Daily Funnel Report"
        subtitle.text = f"Data Analysis - {datetime.now().strftime('%B %d, %Y')}"
        
        # Slide 2: Overview
        overview_slide = prs.slides.add_slide(prs.slide_layouts[1])
        title = overview_slide.shapes.title
        content = overview_slide.placeholders[1]
        
        title.text = "Today's Overview"
        
        # Simple bullet points
        text_frame = content.text_frame
        text_frame.clear()
        
        total_metrics = len(data_summary)
        total_volume = sum(item['total'] for item in data_summary.values())
        
        # Add bullet points
        p = text_frame.add_paragraph()
        p.text = f"• Total metrics tracked: {total_metrics}"
        p.level = 0
        
        p = text_frame.add_paragraph()
        p.text = f"• Total volume: {total_volume:,}"
        p.level = 0
        
        p = text_frame.add_paragraph()
        p.text = "• All data is from yesterday's performance"
        p.level = 0
        
        # Slide 3: Data with Chart
        chart_slide = prs.slides.add_slide(prs.slide_layouts[5])  # Blank layout
        
        # Add title manually
        title_box = chart_slide.shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(1))
        title_frame = title_box.text_frame
        title_frame.text = "Key Metrics"
        title_frame.paragraphs[0].font.size = Pt(28)
        title_frame.paragraphs[0].font.bold = True
        
        # Create and add chart
        chart_path = self.create_simple_chart(data_summary, "Performance Metrics", "metrics_chart.png")
        chart_slide.shapes.add_picture(chart_path, Inches(1), Inches(1.5), Inches(8), Inches(5))
        
        # Slide 4: Summary
        summary_slide = prs.slides.add_slide(prs.slide_layouts[1])
        title = summary_slide.shapes.title
        content = summary_slide.placeholders[1]
        
        title.text = "Summary"
        
        text_frame = content.text_frame
        text_frame.clear()
        
        # Find the highest performing metric
        best_metric = max(data_summary.keys(), key=lambda k: data_summary[k]['total'])
        best_value = data_summary[best_metric]['total']
        
        # Simple summary points
        p = text_frame.add_paragraph()
        p.text = f"• Top performing metric: {best_metric}"
        p.level = 0
        
        p = text_frame.add_paragraph()
        p.text = f"• Highest value: {best_value:,}"
        p.level = 0
        
        p = text_frame.add_paragraph()
        p.text = "• Data shows yesterday's funnel performance"
        p.level = 0
        
        p = text_frame.add_paragraph()
        p.text = "• Review completed successfully"
        p.level = 0
        
        # Save presentation
        ppt_path = os.path.join(self.output_folder, f"funnel_report_{datetime.now().strftime('%Y%m%d')}.pptx")
        prs.save(ppt_path)
        
        print(f"PowerPoint saved: {ppt_path}")
        return ppt_path
    
    def create_voice_script(self, data_summary):
        """
        Create simple voice script for each slide
        """
        scripts = []
        
        # Slide 1 script
        scripts.append("Welcome to today's funnel report. This presentation shows yesterday's performance data.")
        
        # Slide 2 script
        total_metrics = len(data_summary)
        total_volume = sum(item['total'] for item in data_summary.values())
        scripts.append(f"Today we're reviewing {total_metrics} key metrics with a total volume of {total_volume:,} across all stages.")
        
        # Slide 3 script
        best_metric = max(data_summary.keys(), key=lambda k: data_summary[k]['total'])
        scripts.append(f"Here are the key metrics from our funnel. The chart shows {best_metric} is our highest performing area.")
        
        # Slide 4 script
        scripts.append("In summary, the data shows our funnel performance for yesterday. Thank you for reviewing this report.")
        
        return scripts
    
    def create_voice_files(self, scripts):
        """
        Create voice files for each slide
        """
        print("Creating voice files...")
        
        voice_files = []
        
        for i, script in enumerate(scripts):
            try:
                # Create voice file with absolute path
                voice_filename = f"slide_{i+1}_voice.mp3"
                voice_path = os.path.abspath(os.path.join(self.output_folder, voice_filename))
                
                tts = gTTS(text=script, lang='en', slow=False)
                tts.save(voice_path)
                voice_files.append(voice_path)
                print(f"Voice file {i+1} created: {voice_filename}")
            except Exception as e:
                print(f"Error creating voice file {i+1}: {e}")
                voice_files.append(None)
        
        return voice_files
    
    def convert_ppt_to_images_windows(self, ppt_path):
        """
        Convert PowerPoint to images using COM automation (Windows only)
        """
        try:
            import win32com.client
            
            print("Converting PowerPoint slides to images...")
            
            # Start PowerPoint application
            powerpoint = win32com.client.Dispatch("PowerPoint.Application")
            powerpoint.Visible = 1
            
            # Open the presentation with absolute path
            presentation = powerpoint.Presentations.Open(os.path.abspath(ppt_path))
            
            # Create images folder
            images_folder = os.path.abspath(os.path.join(self.output_folder, "slide_images"))
            if not os.path.exists(images_folder):
                os.makedirs(images_folder)
            
            # Export each slide as image
            image_paths = []
            for i, slide in enumerate(presentation.Slides):
                image_filename = f"slide_{i+1:02d}.png"
                image_path = os.path.join(images_folder, image_filename)
                slide.Export(image_path, "PNG", 1920, 1080)  # HD resolution
                image_paths.append(os.path.abspath(image_path))
                print(f"Exported slide {i+1}")
            
            # Close PowerPoint
            presentation.Close()
            powerpoint.Quit()
            
            return image_paths
            
        except ImportError:
            print("Windows PowerPoint automation not available (pywin32 not installed)")
            return None
        except Exception as e:
            print(f"Error converting PowerPoint: {e}")
            return None
    
    def convert_ppt_to_images_libreoffice(self, ppt_path):
        """
        Convert PowerPoint to images using LibreOffice (cross-platform)
        """
        try:
            print("Converting PowerPoint slides to images using LibreOffice...")
            
            # Create images folder
            images_folder = os.path.abspath(os.path.join(self.output_folder, "slide_images"))
            if not os.path.exists(images_folder):
                os.makedirs(images_folder)
            
            # Use LibreOffice to convert with absolute paths
            cmd = [
                "soffice",
                "--headless",
                "--convert-to", "png",
                "--outdir", images_folder,
                os.path.abspath(ppt_path)
            ]
            
            result = subprocess.run(cmd, capture_output=True, text=True)
            
            if result.returncode == 0:
                # Find the generated images
                ppt_name = os.path.splitext(os.path.basename(ppt_path))[0]
                image_files = []
                
                # Look for generated PNG files
                for file in os.listdir(images_folder):
                    if file.endswith('.png') and ppt_name in file:
                        image_files.append(os.path.abspath(os.path.join(images_folder, file)))
                
                image_files.sort()  # Sort to maintain slide order
                return image_files if image_files else None
            else:
                print("LibreOffice conversion failed")
                return None
                
        except FileNotFoundError:
            print("LibreOffice not found on system")
            return None
        except Exception as e:
            print(f"Error with LibreOffice conversion: {e}")
            return None
    
    def create_simple_slide_images(self, data_summary):
        """
        Create simple slide images directly (fallback method)
        """
        print("Creating slide images directly...")
        
        images_folder = os.path.abspath(os.path.join(self.output_folder, "slide_images"))
        if not os.path.exists(images_folder):
            os.makedirs(images_folder)
        
        image_paths = []
        
        # Slide 1: Title
        fig, ax = plt.subplots(figsize=(16, 9))
        ax.text(0.5, 0.6, "Daily Funnel Report", fontsize=48, fontweight='bold', 
                ha='center', va='center')
        ax.text(0.5, 0.4, f"Data Analysis - {datetime.now().strftime('%B %d, %Y')}", 
                fontsize=24, ha='center', va='center')
        ax.set_xlim(0, 1)
        ax.set_ylim(0, 1)
        ax.axis('off')
        ax.set_facecolor('white')
        fig.patch.set_facecolor('white')
        
        slide1_path = os.path.abspath(os.path.join(images_folder, "slide_01.png"))
        plt.savefig(slide1_path, dpi=150, bbox_inches='tight', facecolor='white')
        plt.close()
        image_paths.append(slide1_path)
        
        # Slide 2: Overview
        fig, ax = plt.subplots(figsize=(16, 9))
        ax.text(0.5, 0.8, "Today's Overview", fontsize=36, fontweight='bold', 
                ha='center', va='center')
        
        total_metrics = len(data_summary)
        total_volume = sum(item['total'] for item in data_summary.values())
        
        overview_text = f"""• Total metrics tracked: {total_metrics}
• Total volume: {total_volume:,}
• All data is from yesterday's performance"""
        
        ax.text(0.1, 0.5, overview_text, fontsize=24, ha='left', va='center')
        ax.set_xlim(0, 1)
        ax.set_ylim(0, 1)
        ax.axis('off')
        ax.set_facecolor('white')
        fig.patch.set_facecolor('white')
        
        slide2_path = os.path.abspath(os.path.join(images_folder, "slide_02.png"))
        plt.savefig(slide2_path, dpi=150, bbox_inches='tight', facecolor='white')
        plt.close()
        image_paths.append(slide2_path)
        
        # Slide 3: Chart (reuse existing chart creation)
        fig, ax = plt.subplots(figsize=(16, 9))
        
        # Title
        ax.text(0.5, 0.95, "Key Metrics", fontsize=36, fontweight='bold', 
                ha='center', va='top', transform=ax.transAxes)
        
        # Create chart
        categories = list(data_summary.keys())
        values = [data_summary[cat]['total'] for cat in categories]
        
        colors = ['#FF6B6B', '#4ECDC4', '#45B7D1', '#96CEB4', '#FFEAA7', '#DDA0DD']
        bars = ax.bar(categories, values, color=colors[:len(categories)])
        
        ax.set_ylabel('Count', fontsize=16)
        
        # Add value labels
        for bar, value in zip(bars, values):
            height = bar.get_height()
            ax.text(bar.get_x() + bar.get_width()/2., height + height*0.01,
                    f'{value:,}', ha='center', va='bottom', fontsize=14)
        
        plt.xticks(rotation=45, ha='right')
        plt.tight_layout()
        
        slide3_path = os.path.abspath(os.path.join(images_folder, "slide_03.png"))
        plt.savefig(slide3_path, dpi=150, bbox_inches='tight', facecolor='white')
        plt.close()
        image_paths.append(slide3_path)
        
        # Slide 4: Summary
        fig, ax = plt.subplots(figsize=(16, 9))
        ax.text(0.5, 0.8, "Summary", fontsize=36, fontweight='bold', 
                ha='center', va='center')
        
        best_metric = max(data_summary.keys(), key=lambda k: data_summary[k]['total'])
        best_value = data_summary[best_metric]['total']
        
        summary_text = f"""• Top performing metric: {best_metric}
• Highest value: {best_value:,}
• Data shows yesterday's funnel performance
• Review completed successfully"""
        
        ax.text(0.1, 0.5, summary_text, fontsize=24, ha='left', va='center')
        ax.set_xlim(0, 1)
        ax.set_ylim(0, 1)
        ax.axis('off')
        ax.set_facecolor('white')
        fig.patch.set_facecolor('white')
        
        slide4_path = os.path.abspath(os.path.join(images_folder, "slide_04.png"))
        plt.savefig(slide4_path, dpi=150, bbox_inches='tight', facecolor='white')
        plt.close()
        image_paths.append(slide4_path)
        
        return image_paths
    
    def create_video_automatically(self, image_paths, voice_files):
        """
        Create video automatically using moviepy
        """
        # Import or install moviepy
        try:
            from moviepy.editor import ImageSequenceClip, AudioFileClip, concatenate_videoclips
        except ImportError:
            print("MoviePy not installed. Installing now...")
            try:
                subprocess.check_call([sys.executable, '-m', 'pip', 'install', 'moviepy'])
                print("MoviePy installed successfully! Please restart the program.")
                return None
            except:
                print("Failed to install MoviePy. Video creation skipped.")
                return None
        
        print("Creating video automatically...")
        
        try:
            clips = []
            
            for i, img_path in enumerate(image_paths):
                print(f"Processing slide {i+1}...")
                print(f"Image path: {img_path}")
                print(f"Image exists: {os.path.exists(img_path)}")
                
                if not os.path.exists(img_path):
                    print(f"Image not found: {img_path}")
                    continue
                
                # Determine slide duration based on audio
                duration = 5.0  # Default 5 seconds
                audio_clip = None
                
                if i < len(voice_files) and voice_files[i]:
                    voice_path = voice_files[i]
                    print(f"Voice path: {voice_path}")
                    print(f"Voice exists: {os.path.exists(voice_path)}")
                    
                    if os.path.exists(voice_path):
                        try:
                            audio_clip = AudioFileClip(voice_path)
                            duration = max(audio_clip.duration, 3.0)  # Minimum 3 seconds
                            print(f"Audio loaded successfully, duration: {duration:.1f}s")
                        except Exception as audio_error:
                            print(f"Could not load audio file: {voice_path}")
                            print(f"Audio error: {audio_error}")
                            audio_clip = None
                    else:
                        print(f"Voice file does not exist: {voice_path}")
                
                # Create image clip
                try:
                    img_clip = ImageSequenceClip([img_path], durations=[duration])
                    print(f"Image clip created for slide {i+1}")
                    
                    # Add audio if available
                    if audio_clip:
                        img_clip = img_clip.set_audio(audio_clip)
                        print(f"Audio added to slide {i+1}")
                    
                    clips.append(img_clip)
                    
                except Exception as clip_error:
                    print(f"Error creating clip for slide {i+1}: {clip_error}")
                    continue
            
            if not clips:
                print("No valid clips created")
                return None
            
            print(f"Successfully created {len(clips)} clips")
            
            # Combine all clips
            print("Combining clips into final video...")
            final_video = concatenate_videoclips(clips, method="compose")
            
            # Save video with absolute path
            video_filename = f"funnel_presentation_{datetime.now().strftime('%Y%m%d_%H%M%S')}.mp4"
            video_path = os.path.abspath(os.path.join(self.output_folder, video_filename))
            
            print(f"Saving video to: {video_path}")
            
            # Create temporary directory for moviepy
            temp_dir = tempfile.mkdtemp()
            
            final_video.write_videofile(
                video_path,
                fps=24,
                codec='libx264',
                audio_codec='aac',
                temp_audiofile=os.path.join(temp_dir, 'temp-audio.m4a'),
                remove_temp=True,
                verbose=False,
                logger=None
            )
            
            # Clean up
            final_video.close()
            
            # Clean up clips
            for clip in clips:
                clip.close()
            
            print(f"Video created successfully: {video_filename}")
            return video_path
            
        except Exception as e:
            print(f"Error creating video: {e}")
            print(f"Error type: {type(e).__name__}")
            import traceback
            print("Full traceback:")
            traceback.print_exc()
            return None
    
    def create_simple_video_instructions(self, ppt_path, voice_files):
        """
        Create simple instructions for making the video
        """
        instructions = f"""
HOW TO CREATE YOUR VIDEO:

1. CONVERT SLIDES TO IMAGES:
   - Open your PowerPoint: {ppt_path}
   - Go to File > Export > Change File Type
   - Select PNG Portable Network Graphics Format
   - Click Save As and choose your folder
   - Select "All Slides" when prompted

2. YOUR VOICE FILES ARE READY:
   - Slide 1: {voice_files[0] if voice_files[0] else 'Not created'}
   - Slide 2: {voice_files[1] if voice_files[1] else 'Not created'}
   - Slide 3: {voice_files[2] if voice_files[2] else 'Not created'}
   - Slide 4: {voice_files[3] if voice_files[3] else 'Not created'}

3. EASY VIDEO CREATION OPTIONS:

   Option A - Use PowerPoint (Easiest):
   - In PowerPoint, go to Slide Show > Record Slide Show
   - Play each voice file while recording each slide
   - Export as MP4 when done

   Option B - Use Free Online Tools:
   - Upload slide images to Canva, Loom, or similar
   - Add voice files to each slide
   - Export as video

   Option C - Use Phone/Tablet:
   - Use apps like InShot or iMovie
   - Add slide images in order
   - Add voice files to match each slide

Your presentation is ready! Check the '{self.output_folder}' folder for all files.
        """
        
        # Save instructions with proper encoding for Windows
        instructions_path = os.path.join(self.output_folder, "VIDEO_INSTRUCTIONS.txt")
        with open(instructions_path, 'w', encoding='utf-8') as f:
            f.write(instructions)
        
        print(instructions)
        return instructions_path

def main():
    """
    Simple main function to run everything
    """
    print("SIMPLE EXCEL TO PPT VIDEO MAKER")
    print("=" * 50)
    
    # Ask for Excel file
    excel_file = input("Enter your Excel file path (or press Enter for 'data.xlsx'): ").strip()
    if not excel_file:
        excel_file = 'data.xlsx'
    
    # Check if file exists
    if not os.path.exists(excel_file):
        print(f"File not found: {excel_file}")
        print("Please make sure your Excel file is in the same folder as this script.")
        return
    
    # Ask if user wants automatic video creation
    create_video = input("Do you want to create video automatically? (y/n, default=y): ").strip().lower()
    if not create_video:
        create_video = 'y'
    
    # Create our simple converter
    converter = SimpleExcelToPPT()
    
    # Step 1: Read Excel
    data = converter.read_excel_file(excel_file)
    if data is None:
        return
    
    # Step 2: Analyze data
    summary = converter.analyze_data(data)
    if not summary:
        print("No numeric data found in Excel file")
        return
    
    # Step 3: Create PowerPoint
    ppt_path = converter.create_presentation(summary)
    
    # Step 4: Create voice scripts and files
    scripts = converter.create_voice_script(summary)
    voice_files = converter.create_voice_files(scripts)
    
    # Step 5: Create video automatically if requested
    if create_video == 'y':
        print("\nCreating video automatically...")
        
        # Try different methods to get slide images
        image_paths = None
        
        # Method 1: Try Windows PowerPoint automation
        if sys.platform == "win32":
            image_paths = converter.convert_ppt_to_images_windows(ppt_path)
        
        # Method 2: Try LibreOffice
        if not image_paths:
            image_paths = converter.convert_ppt_to_images_libreoffice(ppt_path)
        
        # Method 3: Create images directly
        if not image_paths:
            print("Using direct image creation method...")
            image_paths = converter.create_simple_slide_images(summary)
        
        # Create video
        if image_paths:
            # Try MoviePy first
            video_path = converter.create_video_automatically(image_paths, voice_files)
            
            if video_path:
                print(f"\nVIDEO CREATED: {video_path}")
            else:
                print("MoviePy video creation failed, trying simple method...")
                # Try simple method as backup
                simple_result = converter.create_simple_video_with_ffmpeg(image_paths, voice_files)
                if simple_result:
                    print("Simple video preparation completed!")
                else:
                    print("Video creation failed, but slide images are available.")
        else:
            print("Could not create slide images for video.")
    
    # Step 6: Create manual video instructions (always create as backup)
    converter.create_simple_video_instructions(ppt_path, voice_files)
    
    print("\nALL DONE!")
    print("Check the 'presentation_output' folder for your files!")
    if create_video == 'y':
        print("Your video should be ready, or check 'VIDEO_INSTRUCTIONS.txt' for manual steps!")
    else:
        print("Read 'VIDEO_INSTRUCTIONS.txt' for video creation steps!")

# Sample data creator for testing
def create_sample_data():
    """
    Create a sample Excel file for testing
    """
    sample_data = {
        'Website Visitors': [1000],
        'Page Views': [800], 
        'Product Clicks': [400],
        'Add to Cart': [200],
        'Checkout Started': [120],
        'Purchase Completed': [80],
        'Revenue': [4000]
    }
    
    df = pd.DataFrame(sample_data)
    df.to_excel('sample_funnel_data.xlsx', index=False)
    print("Sample data created: sample_funnel_data.xlsx")

if __name__ == "__main__":
    # Uncomment the line below to create sample data for testing
    # create_sample_data()
    
    main()