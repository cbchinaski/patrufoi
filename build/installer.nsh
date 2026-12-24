; Fill in Romanian translations missing from NSIS 3.0.4.1 Romanian.nsh
!macro customHeader
  LangString MULTIUSER_TEXT_INSTALLMODE_TITLE ${LANG_ROMANIAN} "Alege utilizatorii"
  LangString MULTIUSER_TEXT_INSTALLMODE_SUBTITLE ${LANG_ROMANIAN} "Alege pentru cine vrei să instalezi $(^NameDA)."
  LangString MULTIUSER_INNERTEXT_INSTALLMODE_TOP ${LANG_ROMANIAN} "Selectează dacă vrei să instalezi $(^NameDA) doar pentru tine sau pentru toți utilizatorii acestui calculator. $(^ClickNext)"
  LangString MULTIUSER_INNERTEXT_INSTALLMODE_ALLUSERS ${LANG_ROMANIAN} "Instalează pentru toți utilizatorii acestui calculator"
  LangString MULTIUSER_INNERTEXT_INSTALLMODE_CURRENTUSER ${LANG_ROMANIAN} "Instalează doar pentru mine"
!macroend

; Ensure the installation directory page is always shown even when updating an existing PatruFoi install.
; Without this, electron-builder's assistedInstaller.nsh skips MUI_PAGE_DIRECTORY via skipPageIfUpdated.
!macro customWelcomePage
  !insertmacro MUI_PAGE_WELCOME

  Function pfShowDirOnUpdateOnly
    ${ifNot} ${isUpdated}
      Abort
    ${endif}
  FunctionEnd

  !define MUI_PAGE_CUSTOMFUNCTION_PRE pfShowDirOnUpdateOnly
  !insertmacro MUI_PAGE_DIRECTORY
!macroend

; Register PatruFoi in Windows RegisteredApplications / Capabilities so it appears in "Deschide cu" / Default Apps.
!macro customInstall
  WriteRegStr SHELL_CONTEXT "Software\PatruFoi\Capabilities" "ApplicationName" "PatruFoi"
  WriteRegStr SHELL_CONTEXT "Software\PatruFoi\Capabilities" "ApplicationDescription" "PatruFoi - suita Office locala (documente, PDF, prezentari, foi de calcul)"
  WriteRegStr SHELL_CONTEXT "Software\PatruFoi\Capabilities\FileAssociations" ".docx" "PatruFoi.Scriitor"
  WriteRegStr SHELL_CONTEXT "Software\PatruFoi\Capabilities\FileAssociations" ".md" "PatruFoi.Markdown"
  WriteRegStr SHELL_CONTEXT "Software\PatruFoi\Capabilities\FileAssociations" ".markdown" "PatruFoi.MarkdownFile"
  WriteRegStr SHELL_CONTEXT "Software\PatruFoi\Capabilities\FileAssociations" ".pdf" "PatruFoi.PDF"
  WriteRegStr SHELL_CONTEXT "Software\PatruFoi\Capabilities\FileAssociations" ".xlsx" "PatruFoi.Tabel"
  WriteRegStr SHELL_CONTEXT "Software\PatruFoi\Capabilities\FileAssociations" ".csv" "PatruFoi.CSV"
  WriteRegStr SHELL_CONTEXT "Software\PatruFoi\Capabilities\FileAssociations" ".pptx" "PatruFoi.Prezentari"
  WriteRegStr SHELL_CONTEXT "Software\PatruFoi\Capabilities\FileAssociations" ".txt" "PatruFoi.Text"
  WriteRegStr SHELL_CONTEXT "Software\RegisteredApplications" "PatruFoi" "Software\PatruFoi\Capabilities"

  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\PatruFoi.exe\shell\open\command" "" '"$INSTDIR\PatruFoi.exe" "%1"'
  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\PatruFoi.exe\SupportedTypes" ".docx" ""
  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\PatruFoi.exe\SupportedTypes" ".md" ""
  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\PatruFoi.exe\SupportedTypes" ".markdown" ""
  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\PatruFoi.exe\SupportedTypes" ".pdf" ""
  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\PatruFoi.exe\SupportedTypes" ".xlsx" ""
  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\PatruFoi.exe\SupportedTypes" ".csv" ""
  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\PatruFoi.exe\SupportedTypes" ".pptx" ""
  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\PatruFoi.exe\SupportedTypes" ".txt" ""

  ; .txt is only offered under "Deschide cu": listing it in package.json fileAssociations would take it over from Notepad.
  WriteRegStr SHELL_CONTEXT "Software\Classes\PatruFoi.Text" "" "Document text"
  WriteRegStr SHELL_CONTEXT "Software\Classes\PatruFoi.Text\DefaultIcon" "" "$INSTDIR\PatruFoi.exe,0"
  WriteRegStr SHELL_CONTEXT "Software\Classes\PatruFoi.Text\shell\open\command" "" '"$INSTDIR\PatruFoi.exe" "%1"'
  WriteRegNone SHELL_CONTEXT "Software\Classes\.txt\OpenWithProgids" "PatruFoi.Text"
!macroend

!macro customUnInstall
  DeleteRegValue SHELL_CONTEXT "Software\RegisteredApplications" "PatruFoi"
  DeleteRegKey SHELL_CONTEXT "Software\PatruFoi"
  DeleteRegKey SHELL_CONTEXT "Software\Classes\Applications\PatruFoi.exe"
  DeleteRegValue SHELL_CONTEXT "Software\Classes\.txt\OpenWithProgids" "PatruFoi.Text"
  DeleteRegKey SHELL_CONTEXT "Software\Classes\PatruFoi.Text"
!macroend
