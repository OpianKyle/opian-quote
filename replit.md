# Replit.md

## Overview

This is a **Financial Quotation Generator** web application built with Flask. It allows users to fill out a multi-section form with client information, investment details, and advisor details, then generates professional quotation documents in both Excel and PDF formats. The application is designed for financial services professionals to streamline the quotation creation process.

## User Preferences

Preferred communication style: Simple, everyday language.

## System Architecture

### Backend Framework
- **Flask** serves as the web framework, handling routing, form processing, and file serving
- **Flask-SQLAlchemy** provides ORM functionality with a declarative base pattern
- The application uses **ProxyFix middleware** for proper handling behind reverse proxies

### Database Layer
- **PostgreSQL** database (configured via `DATABASE_URL` environment variable)
- Single `Quotation` model stores all form data including client info, investment details, and advisor information
- Database tables are auto-created on application startup using `db.create_all()`

### Document Generation
- **openpyxl** generates Excel quotations from a template file located in `attached_assets/`
- **ReportLab** generates PDF versions of the quotations
- Generated files are stored in a `generated_files/` output directory
- Template-based approach uses cell mapping to populate Excel templates with form data

### Frontend Architecture
- **Jinja2 templating** with a base template pattern for consistent layout
- **Tailwind CSS** (via CDN) for styling, following Material Design principles
- **Google Fonts** (Inter) and **Material Icons** for typography and iconography
- Form-centric design optimized for data collection with clear visual hierarchy

### Application Structure
- `app.py` - Application factory, database initialization, Flask configuration
- `main.py` - Entry point that imports routes
- `routes.py` - All HTTP route handlers (form display, generation, downloads)
- `models.py` - SQLAlchemy database models
- `quotation_generator.py` - Document generation logic for Excel and PDF
- `templates/` - Jinja2 HTML templates

### Key Design Decisions
1. **Template-based Excel generation** - Uses an existing Excel template and populates specific cells rather than building from scratch, ensuring consistent formatting
2. **Dual format output** - Both Excel (editable) and PDF (final) versions generated simultaneously
3. **Session-based flash messaging** - User feedback via Flask's flash system with category support for error/success states

## External Dependencies

### Python Packages
- **Flask** - Web framework
- **Flask-SQLAlchemy** - Database ORM integration
- **SQLAlchemy** - Database toolkit
- **openpyxl** - Excel file manipulation
- **ReportLab** - PDF generation
- **Werkzeug** - WSGI utilities (ProxyFix)

### Environment Variables Required
- `DATABASE_URL` - PostgreSQL connection string
- `SESSION_SECRET` - Flask session encryption key

### External CDN Resources
- Tailwind CSS (cdn.tailwindcss.com)
- Google Fonts (Inter font family)
- Material Icons (Google Fonts CDN)

### File Dependencies
- Excel template file at `attached_assets/TEMPLATE_-Quotation_CapAPP_FDN-3Yr_-TEMPLATE-Oct'25_1765280145406.xlsx`
- Output directory `generated_files/` for storing generated documents