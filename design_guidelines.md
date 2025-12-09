# Design Guidelines: Financial Quotation Generator

## Design Approach
**Selected System:** Material Design  
**Rationale:** Optimal for form-heavy, data-collection applications requiring clear visual feedback, strong information hierarchy, and professional appearance. Material's elevation system and input components excel in multi-step forms.

## Core Design Principles
1. **Clarity First:** Every element serves data collection - no decorative distractions
2. **Progressive Disclosure:** Multi-section form with clear visual separation
3. **Professional Trust:** Clean, corporate aesthetic that inspires confidence in financial context
4. **Efficient Workflow:** Streamlined path from input to download

---

## Layout System

**Container Strategy:**
- Max-width: `max-w-4xl` (optimal form width)
- Centered layout: `mx-auto px-6 py-12`
- Form sections: Full-width cards with `p-8` internal spacing

**Spacing Units:** Use Tailwind units of **4, 6, 8, 12** consistently
- Section gaps: `space-y-8`
- Field gaps within sections: `space-y-6`
- Label-to-input: `space-y-2`
- Button spacing: `mt-12`

**Grid Patterns:**
- Two-column for related fields (First Name/Surname): `grid grid-cols-1 md:grid-cols-2 gap-6`
- Single column for standalone fields (Email, ID Number)
- Three-column only for Title dropdowns paired with names: `grid-cols-3`

---

## Typography Hierarchy

**Font Family:** Inter or Roboto via Google Fonts CDN

**Hierarchy:**
- Page Title: `text-3xl font-bold`
- Section Headers: `text-xl font-semibold`
- Field Labels: `text-sm font-medium`
- Input Text: `text-base`
- Helper Text: `text-sm`
- Success Messages: `text-lg font-medium`

**Reading Flow:** Left-aligned throughout, no centered text in forms

---

## Component Library

### Form Sections
- Elevated cards with shadow: `shadow-md rounded-lg`
- Section header with bottom border: `pb-4 border-b-2`
- Consistent internal padding: `p-8`

### Input Fields
**Text Inputs:**
- Height: `h-12`
- Border: `border-2 rounded-lg`
- Padding: `px-4`
- Focus ring: `focus:ring-4 focus:ring-opacity-20`

**Labels:**
- Position: Above input with `mb-2`
- Required indicator: Red asterisk

**Dropdowns/Select:**
- Match text input styling
- Chevron icon on right

**Date Pickers:**
- Native HTML5 date input styled to match
- Calendar icon indicator

### Buttons

**Primary Action (Submit/Generate):**
- Size: `px-8 py-4 text-lg font-semibold`
- Full width on mobile: `w-full md:w-auto`
- Rounded: `rounded-lg`
- Shadow on hover: `hover:shadow-lg transition-shadow`

**Secondary Action (Download):**
- Size: `px-6 py-3 text-base`
- Outlined variant with border-2

### Success/Confirmation Screen
- Centered content: `max-w-md mx-auto text-center`
- Large success icon from Material Icons
- Download button prominent with shadow
- "Generate Another" secondary option

### Navigation/Header
- Simple header with logo/title
- Height: `h-16`
- Horizontal padding: `px-6`
- Shadow: `shadow-sm`

---

## Page Structure

**Main Form Page:**
1. Header with app title
2. Brief instructions (1-2 sentences): `mb-8`
3. Section 1: Client Information Card
4. Section 2: Investment Details Card  
5. Section 3: Financial Advisor Details Card
6. Submit button (full-width on mobile, right-aligned on desktop)

**Success Page:**
1. Centered success icon (Material Icons checkmark circle)
2. "Quotation Generated Successfully" heading
3. Client name + investment amount summary
4. Download Excel button (prominent)
5. Optional PDF download button
6. "Generate Another Quotation" link

---

## Form Validation & Feedback
- Inline validation on blur
- Error messages: `text-sm` below input with error icon
- Required field indicators: Asterisk in label
- Success states: Subtle green accent (mentioned via border treatment, not color name)

---

## Responsive Breakpoints
- Mobile: Stack all inputs single-column
- Tablet (md:): Two-column for paired fields
- Desktop (lg:): Maintain two-column, wider container

---

## Images
**No hero image required.** This is a utility application where immediate access to the form is paramount. Header contains only logo/title - no large visuals.

---

## Accessibility
- All inputs have associated labels
- Tab order follows logical reading flow
- Focus indicators visible on all interactive elements
- Required fields clearly marked
- Error messages linked to inputs via aria-describedby