
import pandas as pd
import os

# Create input folder if it does not exist
os.makedirs("input", exist_ok=True)

data = {
    "Name": [
        "  rahul sharma ",
        "PRIYA SINGH",
        "amit kumar ",
        "Rahul Sharma",
        " neha verma",
        "rohit meena",
        "PRIYA SINGH",
        None,
        "  anjali joshi  "
    ],
    "Email": [
        " RAHUL@GMAIL.COM ",
        "priya@gmail.com",
        "AMIT@GMAIL.COM",
        " RAHUL@GMAIL.COM ",
        None,
        "rohit@gmail.com",
        "priya@gmail.com",
        None,
        " ANJALI@GMAIL.COM "
    ],
    "Age": [22, 23, 21, 22, None, 24, 23, None, 22],
    "City": [
        " JAIPUR ",
        "Delhi",
        " jaipur",
        "JAIPUR",
        "Mumbai",
        " JODHPUR ",
        "Delhi",
        None,
        " UDAIPUR "
    ]
}

df = pd.DataFrame(data)

df.to_excel("input/sample_data.xlsx", index=False)

print("Sample Excel file created successfully!")
print("Location: input/sample_data.xlsx")
