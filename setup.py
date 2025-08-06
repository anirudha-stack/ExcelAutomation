# setup_simple.py
# Simple setup script for beginners

import os
import subprocess
import sys

def install_requirements():
    """Install required packages"""
    print("Installing required packages...")
    
    packages = [
        'pandas==2.0.3',
        'python-pptx==0.6.21', 
        'matplotlib==3.7.2',
        'gTTS==2.3.2',
        'openpyxl==3.1.2',
        'moviepy==1.0.3',
        'Pillow==10.0.0'
    ]
    
    # Add Windows-specific package
    if sys.platform == "win32":
        try:
            import win32com
        except ImportError:
            packages.append('pywin32==306')
            print("Adding Windows PowerPoint automation support...")
    
    for package in packages:
        try:
            print(f"Installing {package}...")
            subprocess.check_call([sys.executable, '-m', 'pip', 'install', package])
            print(f"✓ {package} installed")
        except subprocess.CalledProcessError:
            print(f"✗ Failed to install {package}")
    
    print("Setup complete!")

def create_sample_excel():
    """Create a sample Excel file for testing"""
    import pandas as pd
    
    print("Creating sample Excel file...")
    
    sample_data = {
        'Website Visitors': [1200],
        'Page Views': [950], 
        'Product Clicks': [480],
        'Add to Cart': [240],
        'Checkout Started': [144],
        'Purchase Completed': [96],
        'Revenue USD': [4800]
    }
    
    df = pd.DataFrame(sample_data)
    df.to_excel('sample_funnel_data.xlsx', index=False)
    print("Sample Excel file created: sample_funnel_data.xlsx")

def check_system_requirements():
    """Check if system requirements are met"""
    print("Checking system requirements...")
    
    # Check Python version
    if sys.version_info < (3, 7):
        print("✗ Python 3.7 or higher required")
        return False
    else:
        print(f"✓ Python {sys.version_info.major}.{sys.version_info.minor}")
    
    # Check for LibreOffice (optional but helpful)
    try:
        result = subprocess.run(['soffice', '--version'], capture_output=True, text=True)
        if result.returncode == 0:
            print("✓ LibreOffice found (good for PowerPoint conversion)")
        else:
            print("! LibreOffice not found (PowerPoint conversion may be limited)")
    except FileNotFoundError:
        print("! LibreOffice not found (PowerPoint conversion may be limited)")
        print("  You can download it from: https://www.libreoffice.org/")
    
    return True

def main():
    print("SIMPLE EXCEL TO PPT VIDEO SETUP")
    print("=" * 40)
    
    # Check system requirements
    if not check_system_requirements():
        return
    
    print("\nWhat would you like to do?")
    print("1. Install all packages (recommended)")
    print("2. Create sample data only")
    print("3. Both install and create sample")
    print("4. Check what's already installed")
    
    choice = input("Enter 1, 2, 3, or 4: ").strip()
    
    if choice in ['1', '3']:
        install_requirements()
    
    if choice in ['2', '3']:
        create_sample_excel()
    
    if choice == '4':
        check_installed_packages()
    
    print("\nNEXT STEPS:")
    print("1. Run: python SimpleExcelToPPT.py")
    print("2. Enter your Excel file name when prompted")
    print("3. Choose 'y' for automatic video creation!")
    print("4. Your video will be ready in the 'presentation_output' folder!")

def check_installed_packages():
    """Check which packages are already installed"""
    required_packages = ['pandas', 'python-pptx', 'matplotlib', 'gTTS', 'openpyxl', 'moviepy', 'Pillow']
    
    print("Checking installed packages...")
    for package in required_packages:
        try:
            __import__(package.replace('-', '_'))
            print(f"✓ {package}")
        except ImportError:
            print(f"✗ {package} (not installed)")

if __name__ == "__main__":
    main()
