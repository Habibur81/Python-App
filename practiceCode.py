import pyreadstat

try:
    df, meta = pyreadstat.read_sav('survey.sav')
    print("File loaded successfully!")

except FileNotFoundError:
    print("SAV file not found — check the path!")

except Exception as e:
    print(f"Something went wrong: {e}")