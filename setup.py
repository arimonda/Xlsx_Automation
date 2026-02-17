"""
Setup script for Excel Automation
Handles installation and verification
"""

import subprocess
import sys
import os

# Configure UTF-8 output for Windows
if sys.platform == 'win32':
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except:
        pass  # Fall back to ASCII symbols if UTF-8 not available

# Use ASCII-safe symbols for compatibility
OK_SYMBOL = "[OK]"
FAIL_SYMBOL = "[X]"


def check_python_version():
    """Check if Python version is compatible"""
    print("Checking Python version...")
    version = sys.version_info
    
    if version.major < 3 or (version.major == 3 and version.minor < 8):
        print(f"{FAIL_SYMBOL} Python 3.8+ required. Current version: {version.major}.{version.minor}.{version.micro}")
        return False
    
    print(f"{OK_SYMBOL} Python {version.major}.{version.minor}.{version.micro} detected")
    return True


def install_requirements():
    """Install required packages"""
    print("\nInstalling required packages...")
    
    try:
        subprocess.check_call([
            sys.executable, 
            "-m", 
            "pip", 
            "install", 
            "-r", 
            "requirements.txt",
            "--upgrade"
        ])
        print(f"{OK_SYMBOL} All packages installed successfully")
        return True
    except subprocess.CalledProcessError as e:
        print(f"{FAIL_SYMBOL} Error installing packages: {e}")
        return False


def verify_imports():
    """Verify that all required modules can be imported"""
    print("\nVerifying package imports...")
    
    packages = {
        'openpyxl': 'openpyxl',
        'pandas': 'pandas',
        'xlrd': 'xlrd',
        'xlwt': 'xlwt',
        'xlutils': 'xlutils'
    }
    
    all_ok = True
    for package_name, import_name in packages.items():
        try:
            __import__(import_name)
            print(f"  {OK_SYMBOL} {package_name}")
        except ImportError:
            print(f"  {FAIL_SYMBOL} {package_name} - Import failed")
            all_ok = False
    
    return all_ok


def test_basic_functionality():
    """Test basic Excel automation functionality"""
    print("\nTesting basic functionality...")
    
    try:
        from excel_automation import ExcelAutomation
        
        # Create a test file
        test_file = "_test_setup.xlsx"
        excel = ExcelAutomation(test_file)
        excel.load_workbook()
        excel.select_sheet(sheet_index=0)
        excel.write_data(1, 1, "Test")
        excel.save_workbook()
        
        # Verify file was created
        if os.path.exists(test_file):
            # Clean up
            os.remove(test_file)
            print(f"{OK_SYMBOL} Basic functionality test passed")
            return True
        else:
            print(f"{FAIL_SYMBOL} Test file was not created")
            return False
            
    except Exception as e:
        print(f"{FAIL_SYMBOL} Functionality test failed: {e}")
        return False


def create_workspace_folders():
    """Create workspace folders for organizing files"""
    print("\nCreating workspace folders...")
    
    folders = ['input', 'output', 'reports', 'templates']
    
    for folder in folders:
        try:
            os.makedirs(folder, exist_ok=True)
            print(f"  {OK_SYMBOL} {folder}/")
        except Exception as e:
            print(f"  {FAIL_SYMBOL} Error creating {folder}/: {e}")


def display_next_steps():
    """Display next steps for the user"""
    print("\n" + "=" * 60)
    print("Setup Complete!")
    print("=" * 60)
    
    print("\nNext Steps:")
    print("\n1. Run Quick Start Demo:")
    print("   python quick_start.py")
    
    print("\n2. Try Interactive Menu:")
    print("   python main.py")
    
    print("\n3. Run Example Scripts:")
    print("   python example_basic_operations.py")
    print("   python example_bulk_operations.py")
    print("   python example_reporting.py")
    
    print("\n4. Read Documentation:")
    print("   Open README.md for full documentation")
    
    print("\n5. Import in Your Code:")
    print("   from excel_automation import ExcelAutomation")
    
    print("\n" + "=" * 60)


def main():
    """Main setup process"""
    print("=" * 60)
    print("Excel Automation - Setup")
    print("=" * 60)
    
    # Step 1: Check Python version
    if not check_python_version():
        sys.exit(1)
    
    # Step 2: Install requirements
    if not install_requirements():
        print("\n[WARNING] Package installation failed!")
        print("Try running manually: pip install -r requirements.txt")
        sys.exit(1)
    
    # Step 3: Verify imports
    if not verify_imports():
        print("\n[WARNING] Package verification failed!")
        print("Some packages may not have been installed correctly.")
        sys.exit(1)
    
    # Step 4: Test functionality
    if not test_basic_functionality():
        print("\n[WARNING] Functionality test failed!")
        sys.exit(1)
    
    # Step 5: Create workspace folders
    create_workspace_folders()
    
    # Display next steps
    display_next_steps()


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\nSetup interrupted by user.")
        sys.exit(1)
    except Exception as e:
        print(f"\n{FAIL_SYMBOL} Setup failed with error: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)
