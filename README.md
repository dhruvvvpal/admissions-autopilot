# Admissions Autopilot

Takes a student from application to enrollment with no manual work: form, CRM, emails, payment, mentor assignment and onboarding. Built on Google Apps Script and Google Sheets. "Demo Academy" is a fictional brand used for this portfolio project.

## How it works

```mermaid
flowchart TD
    A[Application form] --> B{Valid and not a duplicate?}
    B -- no --> C[Reject with a message]
    B -- yes --> D[Save to Leads sheet]
    D --> E[Confirmation email with payment link]
    E --> F[Payment: simulated or Razorpay test mode]
    F --> G[Assign least-loaded mentor]
    G --> H[Onboarding email to student]
    G --> I[Notification to mentor]
    G --> J[Row in Enrollments sheet]
    J -.-> K[Zapier: Google Calendar intro call]
```

An hourly job retries failed welcome and onboarding emails, checks for missed payments, assigns mentors to waiting students and sends one reminder after 24 hours.

## Features

| Area | What it does |
|---|---|
| Intake | Server-side validation, duplicate detection, honeypot field |
| CRM | Google Sheet with leads, mentors, logs and a metrics dashboard |
| Payments | Demo mode by default. Razorpay test keys only, verified with the gateway rather than trusted from the redirect |
| Reliability | Script locks against race conditions, email retries, repeat-safe enrollment |
| Scheduling | Zapier turns each enrollment into a mentor intro call in Google Calendar |
| Safety | Form input cannot run as a spreadsheet formula. No keys in the code |

## Project structure

```
src/Code.gs       backend: routes, workflow, emails, hourly job
src/Form.html     application form
src/Pay.html      payment page
tests/test.js     workflow tests with mocked Google and Razorpay services
docs/zapier.md    Zapier setup for the intro call
```

## Setup
1. Create a Google Sheet and open **Extensions > Apps Script**.
2. Replace `Code.gs` with `src/Code.gs`.
3. Add two HTML files named `Form` and `Pay` and paste in the files from `src/`.
4. Run the `setup` function and allow the permissions. It creates the tabs and the hourly trigger.
5. **Deploy > New deployment > Web app**: execute as **Me**, access **Anyone**.
6. Under **Project Settings > Script properties**, add `WEBAPP_URL` with the `/exec` link.
7. Optional: add mentor emails in the `Mentors` tab so mentors get notified.

After a code change: **Deploy > Manage deployments > Edit > New version**.

**Razorpay test mode (optional):** add the script properties `RAZORPAY_KEY_ID` (starts with `rzp_test_`) and `RAZORPAY_KEY_SECRET`. Never commit keys.

**Zapier (optional):** see [docs/zapier.md](docs/zapier.md).

## Tests

```bash
npm test
```

Needs Node.js. No packages to install. The tests cover the workflow logic with mocked services, not the HTML pages or the real Google, Razorpay or Zapier APIs.

## Limitations
- The form is public and emails whatever address is typed. Add a CAPTCHA before real use.
- The Razorpay path has been tested only against a mock.
- Payment is simulated in demo mode, so anyone with the form link can enroll, and with the Zap on, add events to the connected calendar.
- Gmail has a daily sending limit, and Sheets suits small volumes only.
