# Admin Dashboard Page

A static admin dashboard using Tailwind CSS with filter dropdowns and a results table.

## Open the Admin Page

```powershell
Start-Process "c:\Users\snmur\OneDrive\Desktop\TrainingWeb\WebTraining\admin.html"
```

Or use the "Open Admin Page" link on `index.html`.

## Features

- Filters: Requested By, Assigned To, Status
- Table with columns: ID, DATE, SUBJECT, REQUESTED BY, ASSIGN TO, STATUS
- Sample data rendered client-side with simple filtering

## Request Details

- Click a table row to open the Request Details modal.
- From the modal, you can assign the request and add a comment.
- Use the Delete button to remove the request:
	- Requests created via the `index.html` form are removed from localStorage.
	- Seeded sample requests are hidden using a local tombstone list so they no longer appear.
	- A confirmation dialog prevents accidental deletion.

## Customize

- Update sample rows in the `rows` array inside `admin.html`.
- Adjust column headers/classes with Tailwind utilities.
- Replace the "Home" link to fit your navigation.
