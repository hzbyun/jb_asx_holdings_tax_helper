# Virtual environment setup and activate it
python3 -m venv venv
source venv/bin/activate  # Mac/Linux
venv\Scripts\activate     # Windows

# (exit virtual environment)
deactivate

# install required packages
pip install -r requirements.txt

# run program
python cgt_tracker.py

