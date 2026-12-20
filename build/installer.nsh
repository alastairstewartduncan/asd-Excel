; Custom pages for the A.S.D Excel installer.

!macro customHeader
  !define MUI_FINISHPAGE_TITLE "A.S.D Excel is ready"
  !define MUI_FINISHPAGE_TEXT "A.S.D Excel has been installed on your computer.$\r$\n$\r$\nTip: open File > Options to add your name and set up the AI assistant.$\r$\n$\r$\nClick Finish to close Setup."
  !define MUI_FINISHPAGE_RUN_TEXT "Start A.S.D Excel now"
  !define MUI_FINISHPAGE_LINK "Visit the project on GitHub"
  !define MUI_FINISHPAGE_LINK_LOCATION "https://github.com/alastairstewartduncan/asd-Excel"
  !define MUI_UNWELCOMEPAGE_TITLE "Uninstall A.S.D Excel"
  !define MUI_UNWELCOMEPAGE_TEXT "This will remove A.S.D Excel from your computer.$\r$\n$\r$\nYour workbooks are not affected.$\r$\n$\r$\nClick Next to continue."
!macroend

!macro customWelcomePage
  !define MUI_WELCOMEPAGE_TITLE "Welcome to A.S.D Excel"
  !define MUI_WELCOMEPAGE_TEXT "Setup will install A.S.D Excel ${VERSION} on your computer.$\r$\n$\r$\nA.S.D Excel is a spreadsheet with Microsoft Excel (.xlsx) and CSV support, formulas, charts, filters, templates, printing and a built-in AI data assistant.$\r$\n$\r$\nClick Next to continue."
  !insertmacro MUI_PAGE_WELCOME
!macroend
