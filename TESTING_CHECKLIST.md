# Browser and CommCare test checklist

- [ ] Launch hosted app and see the Medium PDM sample without uploading anything
- [ ] On the Easy sample, verify questions, fixed options, and no unresolved issues
- [ ] On the Medium sample, confirm the three proposed male/female/total calculations and clarify the invalid question reference
- [ ] On the Advanced sample, see invalid references to labels or unknown IDs and ensure they cannot be silently accepted
- [ ] Download audit JSON, refresh, and restore clarification decisions for the same workbook
- [ ] Download normalized XLSForm
- [ ] Generate XML with `pyxform` installed in the runtime
- [ ] Import the XML into a new CommCare test form; verify the choices are normal fixed choices
- [ ] Test consent skip, calculation values, constraints, and a completed submission
- [ ] Check no confidential forms or participant data were published to GitHub or a public host
