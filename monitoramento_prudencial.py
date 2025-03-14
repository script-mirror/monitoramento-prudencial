import os
import re
import glob
from src.constants import PATH_CARTEIRAS, PATH_DCIDE, REPOSITORIO_SHAREPOINT

def get_latest_carteira_file():
    """
    Find the latest portfolio file in the Carteiras folder based on the timestamp in the filename.
    
    The file format is expected to be: 'Portifólio_(V2)_YYYYMMDDHHMMSSNNN.csv'
    """
    carteira_files = glob.glob(os.path.join(PATH_CARTEIRAS, "Portifólio_(V2)_*.csv"))
    
    if not carteira_files:
        raise FileNotFoundError("No portfolio files found in the Carteiras folder")
    
    # Extract the timestamp from the filename and use it to sort the files
    # Format is 'Portifólio_(V2)_YYYYMMDDHHMMSSNNN.csv'
    latest_file = max(carteira_files, key=lambda x: os.path.basename(x).split('_')[-1].split('.')[0])
    
    return os.path.basename(latest_file)

def get_latest_event():
    """
    Find the latest event number by checking the DCide files.
    DCide files should be named like 'DCide XXXXXXXXX.xlsx' where XXXXXXXXX is the event number.
    """
    if not os.path.exists(PATH_DCIDE):
        raise FileNotFoundError(f"DCide directory path not found: {PATH_DCIDE}")
    
    # Find all DCide files
    dcide_files = glob.glob(os.path.join(PATH_DCIDE, "DCide *.xlsx"))
    
    if not dcide_files:
        # If no DCide files are found, return a default event number based on current date
        import datetime
        today = datetime.datetime.now()
        return int(f"{today.year}{today.month:02d}001")
    
    # Extract event numbers from filenames
    event_numbers = []
    for file_path in dcide_files:
        filename = os.path.basename(file_path)
        # Extract numbers from the filename
        match = re.search(r'DCide (\d{9})\.xlsx', filename)
        if match:
            event_numbers.append(int(match.group(1)))
    
    if not event_numbers:
        # If no valid event numbers found, use default
        import datetime
        today = datetime.datetime.now()
        return int(f"{today.year}{today.month:02d}001")
    
    # Return the maximum (latest) event number
    return max(event_numbers)
