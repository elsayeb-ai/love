# Barshe Cost Estimator v3

A construction BOQ/cost-estimation web application based on the uploaded Addis BOQ calculator guideline and the existing Barshe prototype.

## Main features
- Separate **Client** registration/login and **Admin** login.
- No public Admin registration.
- Role-based API protection: client endpoints cannot access admin endpoints.
- Project information, structure, finishes, electrical/sanitary inputs.
- Editable activity-by-activity BOQ quantities and unit rates.
- Addis Ababa starting-rate preset plus regional presets for Hawassa, Wolaita Sodo, Areka and Other Ethiopia.
- Automatic subtotal, VAT and total.
- Client project saving/loading.
- Export to Excel and PDF.
- Export is locked until a 200 ETB TeleBirr payment is submitted.
- TeleBirr recipient is configurable and defaults to **+251955325855**.
- Transaction code is submitted for **admin verification** before export.
- Admin dashboard can manage clients, BOQ/rates, and payment requests.
- Admin can approve/reject payment requests.
- Admin can change the export fee and recipient number.
- Admin can enable/disable rates and edit default quantities/rates.

## Important TeleBirr limitation
This package does **not** pretend to create or verify a TeleBirr transaction. A real payment gateway/API requires the merchant credentials and approved TeleBirr integration supplied by the merchant. The app therefore implements a safe payment workflow:
1. Client sees the configured recipient and amount.
2. Client makes the payment using their TeleBirr account.
3. Client enters the TeleBirr transaction code.
4. The request is sent to the server.
5. Admin verifies it and approves/rejects it.
6. Only an approved request unlocks export.

Do not put TeleBirr secrets in browser JavaScript.

## Run locally
1. Install Node.js 18+.
2. Copy `.env.example` to `.env` and set a strong `JWT_SECRET` and admin password.
3. Run:
   `npm install`
4. Start:
   `npm start`
5. Open:
   `http://localhost:3000`

The app creates `data/db.json` automatically.

## Production checklist
- Put the app behind HTTPS.
- Use a strong random JWT secret.
- Replace JSON persistence with a managed database.
- Add rate limiting, CSRF protection and audit logging.
- Connect the payment workflow to an approved TeleBirr merchant/API integration.
- Back up the database.
- Change the default admin credentials before deployment.
