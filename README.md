# 16oz Inventory Health

Streamlit app for analyzing 16oz inventory health from two NetSuite-style XML Spreadsheet exports:

- Available inventory export with `Name`, `Available`, and `Total Value`
- Last 90 days sales export with `Item Name` and `Sum of Total Item Quantity`

The app calculates inventory value by health category, days on hand, sell-through rate, and recommended actions.

## Run Locally

```powershell
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## Deploy On Streamlit Community Cloud

1. Push this folder to a GitHub repository.
2. In Streamlit Community Cloud, create a new app from the repository.
3. Set the main file path to `app.py`.
4. Deploy.
