# Expo Events & Staffing Management System

## Overview
A production-ready, single-file HTML application for managing home improvement expo events and staff assignments across multiple markets (NTX, HTX, CTX, STX, ETX, College Station).

## File Information
- **Location**: `events-staffing.html`
- **Size**: 176 KB (self-contained)
- **Technology**: Pure HTML, CSS, and JavaScript (no external libraries)
- **Compatibility**: All modern browsers (Chrome, Firefox, Safari, Edge)

## Features

### Tab 1: Events Calendar
- View all 59 events in a calendar grid layout or list view
- Filter by event name, month, and market
- Color-coded event chips by market
- Click events to view full details and current sign-ups
- Admin controls for adding, editing, or deleting events (PIN protected)
- CSV export functionality

### Tab 2: Event Sign-Up
- Browse events grouped by month
- Complete registration form with validation
- Dynamic shift selection based on selected event
- Duplicate prevention (email + event)
- Success confirmation with contact information
- Form fields: Full Name, Manager, Market, Department, Phone, Email, Shift, Arrival Time, Hours, Commitment, Comments

### Tab 3: Coverage & Gaps
- Real-time staffing statistics (Total, Fully Staffed, Partial, Understaffed, Gaps)
- Filter by market, month, and staffing status
- Visual progress bars for each event
- Color-coded rows (green=full, yellow=partial, red=understaffed)
- Drill-down details showing all sign-ups with contact information
- CSV export with gap analysis

### Tab 4: Shift Assignments (Admin-Only)
- PIN-protected access (PIN: 2563)
- Create assignments from existing sign-ups
- Remove sign-ups with confirmation
- Track all assignments with dates, times, and notes
- Conflict detection support
- CSV export of assignments

### Tab 5: Company Calendar
- Full monthly view of all events across all markets
- Market legend with color coding
- Month navigation with prev/next buttons
- Quick event details on click
- CSV export by month

## Configuration

### Admin PIN
- Default PIN: `2563`
- Used for: Shift Assignments tab, Event management
- Storage: sessionStorage (per-session, doesn't persist after browser close)

### Google Apps Script Integration
- Endpoint: `https://script.google.com/macros/s/AKfycbwZ4DBct3UKwdpLTzlKK6FT9pqSlLZfIn8wPCOamRaXmJ5V8dpNh1W7xSZZLUT9DboEBA/exec`
- Method: POST with Content-Type: text/plain
- Action: `submitEventSignup`
- Fallback: localStorage for offline access

### Data Storage
- **Frontend Cache**: localStorage keys:
  - `expoSignups`: All event sign-ups
  - `expoAssignments`: All shift assignments
- **Session Data**: sessionStorage key:
  - `expoAdmin`: Admin authentication state

## Events Data
All 59 events are embedded in the HTML with:
- Event ID, Name, Market, Venue, Venue Address
- Dates (startDate, endDate) with realistic 2026 dates
- Hours, Cost, Status
- Staff Needed (default 4)
- Shift Times (9am-1pm, 1pm-5pm, 5pm-close)
- Arrival Instructions

## Responsive Design
- Desktop: Full multi-column layout
- Tablet: Optimized grid layouts
- Mobile: Single-column stacked interface
- All tables, calendars, and forms adapt to screen size

## Color System
```
Navy Header: #1B3A5C
Teal Accent: #4CA8B1
Market Colors:
  NTX: #2E86C1 (Blue)
  HTX: #E74C3C (Red)
  CTX: #27AE60 (Green)
  STX: #F39C12 (Orange)
  ETX: #8E44AD (Purple)
  College Station: #1ABC9C (Cyan)
```

## Contact Information
- **Lauren Kingsley**
- Phone: 864-404-6735
- Email: lkingsley@conversionosiq.com

## Deployment Notes
1. The file is completely self-contained - no additional files needed
2. Place in web root or subdirectory accessible via URL
3. No build process or compilation required
4. Works both online and offline (with localStorage fallback)
5. Update the Apps Script URL if a different endpoint is needed

## Browser Support
- Chrome 90+
- Firefox 88+
- Safari 14+
- Edge 90+

## Performance
- Fast load time: ~176 KB total (including embedded logo and all data)
- Efficient DOM manipulation using vanilla JavaScript
- localStorage-based caching for instant data access
- No third-party dependencies

## Future Enhancements
- Add conflict detection notifications
- Integrate email notifications for sign-ups
- Add user authentication
- Implement data synchronization with backend database
- Add print-to-PDF functionality for reports
- Mobile app version

---

**Version**: 1.0  
**Last Updated**: March 14, 2026  
**Created for**: Expo Home Improvement
