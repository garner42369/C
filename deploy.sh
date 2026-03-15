#!/bin/bash

# 1. Update system packages
echo "Updating system packages..."
sudo apt-get update && sudo apt-get upgrade -y

# 2. Install Python3 and pip (if not installed)
echo "Installing Python3 and pip..."
sudo apt-get install -y python3 python3-pip git

# 3. Clone the repository (Replace <your-repo-url> with actual URL if needed)
# echo "Cloning repository..."
# git clone <your-repo-url> paper-formatter
# cd paper-formatter

# 4. Create a virtual environment (Recommended)
echo "Setting up virtual environment..."
sudo apt-get install -y python3-venv
python3 -m venv venv
source venv/bin/activate

# 5. Install dependencies
echo "Installing dependencies..."
pip install --upgrade pip
pip install -r requirements.txt

# 6. Run Streamlit app in the background (using nohup)
echo "Starting Streamlit app..."
nohup streamlit run app.py --server.port 8501 --server.address 0.0.0.0 > streamlit.log 2>&1 &

# 7. Add auto-cleanup cron job (Clean /tmp files older than 1 hour)
echo "Setting up auto-cleanup cron job..."
(crontab -l 2>/dev/null; echo "0 * * * * find /tmp -maxdepth 1 -name 'tmp*' -type d -mmin +60 -exec rm -rf {} +") | crontab -

echo "Deployment complete! App is running on port 8501."
echo "You can check logs with: tail -f streamlit.log"
