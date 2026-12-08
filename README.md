# 05. Bulk Email Software (Gửi mail hàng loạt)

> **Category:** App · Running · **Languages:** `Python`, `HTML / CSS` · **Runtime:** Windows Desktop (.exe · PyInstaller)

## Overview
- **EN:** Packaged .exe desktop tool (AutoMail / MailMerge) enabling IT teams to send personalized HTML bulk emails via Microsoft Outlook COM for onboarding, Office 365 resets, Wi-Fi/printer setup, and iSAMS credentials.
- **VI:** Bộ công cụ AutoMail & MailMerge đóng gói thành file .exe cho phép phòng IT gửi hàng trăm email onboarding/thông báo (tài khoản M365, mật khẩu, Wi-Fi, mã máy in, iSAMS) cá nhân hóa qua Microsoft Outlook.

## Preview

![Bulk Email Software](../../assets/bulkemail.png)

## Architecture & Execution Flow

```mermaid
flowchart LR
    A["Excel Staff List"] -->|"Parse & Validate"| B["Python CustomTkinter App"]
    C["HTML Email Templates"] -->|"Merge Fields"| B
    B -->|"Live Preview"| D["IT Operator"]
    B -->|"Outlook COM (pywin32)"| E["Send / Draft / Schedule"]
    E -->|"Log"| F["CSV History"]
```

## Key Features & Modules
### English
- Excel dataset parser (pandas) with automated missing-attribute validation.
- Multi-template HTML engine (M365 onboarding, Wi-Fi, PaperCut, iSAMS) with live preview.
- Outlook COM dispatch (pywin32), attachment support, CSV history log, and scheduler.

### Tiếng Việt
- Đọc file danh sách Excel (pandas) và kiểm tra tự động các trường dữ liệu bị thiếu.
- Hệ thống mẫu HTML đa dạng (onboarding M365, cấp Wi-Fi, mã in PaperCut, iSAMS) + xem trước.
- Gửi qua Outlook COM (pywin32), đính kèm file, ghi log CSV và hẹn giờ gửi tự động.

## Tech Stack
`Python`, `Outlook COM`, `Excel`, `CustomTkinter`

---
*Part of [Trương Quốc Phong's IT & Automation Portfolio](../../README.md).*
