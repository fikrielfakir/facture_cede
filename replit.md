# Invoice Management System

## Overview

This is a desktop invoice management system built with Python and Tkinter. The application processes Excel files to manage invoice data, with capabilities for reading, analyzing, and manipulating invoice information. It includes a SQLite database for storing reference data and uses configurable parameters for various business logic calculations related to different product types and thresholds. The system now features an optimized tabbed interface with manual invoice entry capabilities and Excel template integration.

## User Preferences

Preferred communication style: Simple, everyday language.

## Recent Changes

### Interface Optimization (Latest Update)
- **Enhanced Tabbed Interface**: Reorganized the application with a modern tabbed layout including File Processing, Manual Invoice Entry, Configuration, References, and Logs tabs
- **Manual Invoice Creation**: Added comprehensive manual invoice entry with itemized billing, automatic calculations, and template integration
- **Excel Template Support**: Users can now load their own Excel invoice templates and fill them with manual invoice data
- **Improved Styling**: Added modern button styles (Accent, Success, Danger) and better visual organization
- **Database Enhancement**: Fixed database initialization issues and added automatic default reference creation
- **Template Preservation**: The system maintains the original template file intact while creating new filled invoices

## System Architecture

### Frontend Architecture
- **GUI Framework**: Tkinter-based desktop application with a main window (1400x900 pixels) featuring a tabbed interface
- **UI Components**: Uses ttk widgets for modern appearance with custom styling, includes scrolled text areas for logging, and responsive grid layouts
- **Layout**: Single-window application with minimum size constraints (1200x800) organized in 5 main tabs:
  - **File Processing Tab**: Excel file processing with enhanced file selection and processing options
  - **Manual Invoice Tab**: Complete manual invoice creation with template integration and itemized billing
  - **Configuration Tab**: Scrollable configuration panel with organized sections for pricing, thresholds, and business logic
  - **References Tab**: Reference management with type-specific views and CRUD operations
  - **Logs Tab**: Real-time application logging with timestamps and clear formatting

### Backend Architecture
- **Core Language**: Python with object-oriented design using the `InvoiceManagementApp` class
- **Excel Processing**: OpenPyXL library for reading and manipulating Excel workbooks
- **Data Processing**: Column-based data extraction (columns A through H) with configurable business logic
- **Configuration Management**: JSON-based configuration system with fallback to default values

### Data Storage Solutions
- **Primary Database**: SQLite database (`references.db`) with enhanced schema including:
  - Reference items with type categorization and timestamps
  - Invoice storage with customer information and totals
  - Invoice items with detailed line-item tracking
  - Proper indexing for performance optimization
- **Configuration Storage**: JSON file (`config.json`) for application settings and business parameters
- **File Processing**: Excel files (.xlsx) as primary data input source
- **Template Management**: Excel template files for invoice generation with preservation of original templates

### Business Logic Configuration
- **Product Types**: Support for three product dimensions (20x20, 25x40, 25x50) with individual pricing and box configurations
- **Threshold System**: Configurable large/small thresholds for different processing logic
- **Calculation Parameters**: Configurable multipliers, proportions, and line limits for business calculations
- **Randomization**: Built-in random number generation for various calculations
- **Invoice Processing**: Manual invoice creation with automatic total calculations and French number-to-words conversion
- **Template Integration**: Dynamic Excel template filling with configurable cell mappings

### Error Handling and Logging
- **Safe Logging**: Defensive programming approach with safe logging functions
- **UI Feedback**: Integrated logging area within the application interface
- **Exception Handling**: Graceful handling of UI component availability

## External Dependencies

### Python Libraries
- **tkinter**: Built-in GUI framework for desktop interface
- **openpyxl**: Excel file reading and manipulation
- **sqlite3**: Built-in SQLite database interface
- **json**: Built-in JSON configuration handling
- **datetime**: Built-in date/time utilities
- **random**: Built-in random number generation
- **os**: Built-in operating system interface

### File Dependencies
- **Excel Files**: Primary data source requiring .xlsx format
- **SQLite Database**: Local database file for persistent storage
- **JSON Configuration**: External configuration file for business parameters

### System Requirements
- **Operating System**: Cross-platform (Windows, macOS, Linux)
- **Python Version**: Compatible with standard Python installations
- **File System Access**: Requires read/write permissions for database and configuration files