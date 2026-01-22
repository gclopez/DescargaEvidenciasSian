#pragma compile(Console, True)
Opt("MustDeclareVars", 1)

#include <Excel.au3>
#include <MsgBoxConstants.au3>

#include "wd\wd_core.au3"
#include "wd\wd_helper.au3"
#include "wd\wd_capabilities.au3"

; >>> MODULO PROBADO DE PDF (Plan B)
#include "mod_pdf.au3"

Global Const $gIni = @ScriptDir & "\config.ini"
Global $gSession = ""
Global $gDownloadDir = ""

; ============================================================
; MAIN
; ============================================================

If Not FileExists($gIni) Then
    MsgBox($MB_ICONERROR, "SIAN Piloto", "No existe config.ini en: " & $gIni)
    Exit 1
EndIf

Local $sBaseUrl = IniRead($gIni, "SIAN", "BaseUrl", "https://sian.imssbienestar.gob.mx")
Local $sExcel   = IniRead($gIni, "INPUT", "ExcelFile", "")
Local $sSheet   = IniRead($gIni, "INPUT", "Sheet", "descargas")
Local $iRow     = Int(IniRead($gIni, "INPUT", "StartRow", "2"))

$gDownloadDir = IniRead($gIni, "OUTPUT", "DownloadDir", "D:\REPORTER_2026\PRUEBAS\salida_pdfs")
If StringRight($gDownloadDir, 1) = "\" Then $gDownloadDir = StringTrimRight($gDownloadDir, 1)
If Not FileExists($gDownloadDir) Then DirCreate($gDownloadDir)

; ===== Debug
$_WD_DEBUG = $_WD_DEBUG_Info
_WD_Option("console", ConsoleWrite)

; ===== Driver / Puerto
Local $sDriver = IniRead($gIni, "DRIVER", "ChromeDriver", "chromedriver.exe")
If Not StringInStr($sDriver, ":\") Then $sDriver = @ScriptDir & "\" & $sDriver

Local $iMinPort = Int(IniRead($gIni, "DRIVER", "MinPort", "5555"))
Local $iMaxPort = Int(IniRead($gIni, "DRIVER", "MaxPort", "5600"))
Local $bVerbose = (IniRead($gIni, "DRIVER", "Verbose", "1") = "1")

_WD_Option("Driver", $sDriver)

Local $iPort = _WD_GetFreePort($iMinPort, $iMaxPort)
_WD_Option("Port", $iPort)

Local $sParams = "--port=" & $iPort
If $bVerbose Then $sParams &= " --verbose"
_WD_Option("DriverParams", $sParams)

; ===== Capabilities
_WD_CapabilitiesStartup()
_WD_CapabilitiesAdd("alwaysMatch", "browserName", "chrome")
_WD_CapabilitiesAdd("alwaysMatch", "w3c", True)

; Nota: Plan B no depende de descarga automática, pero dejamos prefs útiles
Local $sChromeOpts = _
'{' & _
'  "args": [' & _
'    "--disable-notifications"' & _
'  ],' & _
'  "excludeSwitches": ["enable-automation"],' & _
'  "prefs": {' & _
'    "download.default_directory":"' & StringReplace($gDownloadDir, "\", "\\") & '",' & _
'    "download.prompt_for_download": false,' & _
'    "download.directory_upgrade": true,' & _
'    "plugins.always_open_pdf_externally": true,' & _
'    "safebrowsing.enabled": true,' & _
'    "credentials_enable_service": false,' & _
'    "profile.password_manager_enabled": false' & _
'  }' & _
'}'
_WD_CapabilitiesAdd("alwaysMatch", "goog:chromeOptions", $sChromeOpts)

Local $sCaps = _WD_CapabilitiesGet()

; ===== START WEBDRIVER
_WD_Startup()
If @error Then
    MsgBox(16, "Error", "_WD_Startup falló: " & @error & " / " & @extended)
    Exit 1
EndIf

$gSession = _WD_CreateSession()
If @error Or $gSession = "" Then
    MsgBox(16, "Error", "_WD_CreateSession falló: " & @error & @CRLF & _WD_LastHTTPResponse())
    _WD_Shutdown()
    Exit 1
EndIf

; ===== LEER 1 REGISTRO DEL EXCEL (PILOTO)
Local $OS="", $REMID="", $STATUS="", $A1="", $A2=""
If Not _ReadRowExcel($sExcel, $sSheet, $iRow, $OS, $REMID, $STATUS, $A1, $A2) Then
    MsgBox($MB_ICONWARNING, "SIAN Piloto", "No pude leer REMID del Excel. Revisa ExcelFile/Sheet/StartRow en config.ini.")
    _End()
    Exit 0
EndIf

ConsoleWrite("INPUT => OS=" & $OS & " REMID=" & $REMID & " STATUS=" & $STATUS & " A1=" & $A1 & " A2=" & $A2 & @CRLF)

; ===== Ir al sitio
_WD_Navigate($gSession, $sBaseUrl)
_WD_LoadWait($gSession)
Sleep(250)

; ===== Asegurar sesión (Login) y esperar /ordenes-suministro
If Not _EnsureSessionAndWaitHome($sBaseUrl) Then
    MsgBox($MB_ICONERROR, "SIAN Piloto", "No pude asegurar sesión y llegar a /ordenes-suministro.")
    _End()
    Exit 1
EndIf

; ===== Ir a /ordenes-remision
_WD_Navigate($gSession, $sBaseUrl & "/ordenes-remision")
_WD_LoadWait($gSession)
Sleep(800)

If _IsLoginDetected() Then
    If SIAN_Login($gSession, $gIni) <> 1 Then
        MsgBox($MB_ICONERROR, "SIAN Piloto", "Falló login al intentar entrar a remisiones.")
        _End()
        Exit 1
    EndIf
    _WD_Navigate($gSession, $sBaseUrl & "/ordenes-remision")
    _WD_LoadWait($gSession)
    Sleep(800)
EndIf

; ===== FILTRAR REMID
If Bandeja_FiltrarREMID($gSession, $REMID) <> 1 Then
    MsgBox($MB_ICONERROR, "SIAN Piloto", "Falló Filtrar para REMID: " & $REMID & @CRLF & _WD_LastHTTPResponse())
    _End()
    Exit 1
EndIf

; ===== CLICK EN FILA POR REMID (JS)
If Bandeja_ClickRowByREMID_JS($gSession, $REMID) <> 1 Then
    MsgBox($MB_ICONERROR, "SIAN Piloto", "No pude dar clic en la fila del REMID: " & $REMID & @CRLF & _WD_LastHTTPResponse())
    _End()
    Exit 1
EndIf

; ===== Esperar /ordenes-remision/consulta
If Bandeja_WaitConsultaRemision($gSession, 25000) <> 1 Then
    MsgBox($MB_ICONERROR, "SIAN Piloto", "No llegó a /ordenes-remision/consulta (timeout).")
    _End()
    Exit 1
EndIf

; ===== LOGICA PDFs según STATUS (Plan B)
Select
    Case $STATUS = "Recibida por OL"
        Local $p1 = Remision_SavePdfFromConsulta($gSession, $gDownloadDir, "Orden de remisión OL", $A1, 90000)
        If @error Or $p1 = "" Then
            MsgBox($MB_ICONERROR, "SIAN Piloto", "Falló guardar OL. REMID=" & $REMID)
            _End()
            Exit 1
        EndIf

    Case $STATUS = "Recibida a OL"
        Local $p1 = Remision_SavePdfFromConsulta($gSession, $gDownloadDir, "Orden de remisión OL", $A1, 90000)
        If @error Or $p1 = "" Then
            MsgBox($MB_ICONERROR, "SIAN Piloto", "Falló guardar OL. REMID=" & $REMID)
            _End()
            Exit 1
        EndIf

        Local $p2 = Remision_SavePdfFromConsulta($gSession, $gDownloadDir, "Orden de remisión sellada", $A2, 90000)
        If @error Or $p2 = "" Then
            MsgBox($MB_ICONERROR, "SIAN Piloto", "Falló guardar SELLADA. REMID=" & $REMID)
            _End()
            Exit 1
        EndIf

    Case $STATUS = "Recibida completa"
        Local $p1 = Remision_SavePdfFromConsulta($gSession, $gDownloadDir, "Orden de remisión sellada", $A1, 90000)
        If @error Or $p1 = "" Then
            MsgBox($MB_ICONERROR, "SIAN Piloto", "Falló guardar SELLADA. REMID=" & $REMID)
            _End()
            Exit 1
        EndIf

    Case Else
        MsgBox($MB_ICONWARNING, "SIAN Piloto", "STATUS no contemplado para descarga: " & $STATUS)
EndSelect

MsgBox($MB_ICONINFORMATION, "SIAN Piloto", _
    "OK" & @CRLF & _
    "OS=" & $OS & @CRLF & _
    "REMID=" & $REMID & @CRLF & _
    "STATUS=" & $STATUS & @CRLF & _
    "Archivo1=" & $A1 & @CRLF & _
    "Archivo2=" & $A2)

_End()
Exit 0


; ============================================================
; FUNCIONES
; ============================================================

Func _ReadRowExcel($path, $sheet, $row, ByRef $os, ByRef $remid, ByRef $status, ByRef $a1, ByRef $a2)
    If $path = "" Or Not FileExists($path) Then Return False
    Local $oExcel = _Excel_Open(False, False, False, False)
    If @error Then Return False

    Local $oWb = _Excel_BookOpen($oExcel, $path)
    If @error Then
        _Excel_Close($oExcel)
        Return False
    EndIf

    $os     = _Excel_RangeRead($oWb, $sheet, "A" & $row)
    $remid  = _Excel_RangeRead($oWb, $sheet, "B" & $row)
    $status = _Excel_RangeRead($oWb, $sheet, "C" & $row)
    $a1     = _Excel_RangeRead($oWb, $sheet, "D" & $row)
    $a2     = _Excel_RangeRead($oWb, $sheet, "E" & $row)

    _Excel_BookClose($oWb, False)
    _Excel_Close($oExcel)

    $remid = StringStripWS($remid & "", 3)
    $status = StringStripWS($status & "", 3)
    $a1 = StringStripWS($a1 & "", 3)
    $a2 = StringStripWS($a2 & "", 3)
    Return ($remid <> "")
EndFunc


Func _IsLoginDetected()
    Local $u = _WD_Action($gSession, "url")
    If Not @error And StringInStr($u, "/login") Then Return True

    Local $el = _WD_FindElement($gSession, $_WD_LOCATOR_ByXPath, "//input[@id='frmLogin:txtCorreo']", Default, True)
    If @error = 0 And $el <> "" Then Return True

    Return False
EndFunc



Func _EnsureSessionAndWaitHome($sBaseUrl)
    If _IsLoginDetected() Then
        If SIAN_Login($gSession, $gIni) <> 1 Then Return False
    Else
        _WD_Navigate($gSession, $sBaseUrl & "/ordenes-suministro")
        _WD_LoadWait($gSession)
        Sleep(250)
        If _IsLoginDetected() Then
            If SIAN_Login($gSession, $gIni) <> 1 Then Return False
        EndIf
    EndIf

    If Not _WaitUrlContains("/ordenes-suministro", 40000) Then Return False
    Return True
EndFunc


Func _WaitUrlContains($needle, $timeoutMs)
    Local $t0 = TimerInit()
    While TimerDiff($t0) < $timeoutMs
        Local $u = _WD_Action($gSession, "url")
        If Not @error And StringInStr($u, $needle) Then Return True
        Sleep(250)
    WEnd
    Return False
EndFunc


Func SIAN_Login($sSession, $sIniPath)
    Local $sBase = IniRead($sIniPath, "SIAN", "BaseUrl", "https://sian.imssbienestar.gob.mx")
    Local $sEmail = IniRead($sIniPath, "SIAN", "Email", "")
    Local $sPass  = IniRead($sIniPath, "SIAN", "Password", "")

    If $sEmail = "" Or $sPass = "" Then
        ConsoleWrite("ERROR: Email/Password vacíos en config.ini" & @CRLF)
        Return SetError(10, 0, 0)
    EndIf

    _WD_Navigate($sSession, $sBase & "/login")
    _WD_LoadWait($sSession)

    Local $xEmail = "//input[@id='frmLogin:txtCorreo']"
    Local $xPass  = "//input[@type='password']"
    Local $xBtn   = "//button[contains(.,'Iniciar sesión') or @type='submit']"

    Local $elEmail = _WD_WaitElement($sSession, $_WD_LOCATOR_ByXPath, $xEmail, 500, 20000)
    If @error Then Return SetError(1, 0, 0)
    _WD_ElementAction($sSession, $elEmail, "click")
    _WD_ElementAction($sSession, $elEmail, "clear")
    _WD_ElementAction($sSession, $elEmail, "value", $sEmail)

    Local $elPass = _WD_WaitElement($sSession, $_WD_LOCATOR_ByXPath, $xPass, 500, 20000)
    If @error Then Return SetError(2, 0, 0)
    _WD_ElementAction($sSession, $elPass, "click")
    _WD_ElementAction($sSession, $elPass, "clear")
    _WD_ElementAction($sSession, $elPass, "value", $sPass)

    Local $elBtn = _WD_WaitElement($sSession, $_WD_LOCATOR_ByXPath, $xBtn, 500, 20000)
    If @error Then Return SetError(3, 0, 0)
    _WD_ElementAction($sSession, $elBtn, "click")

    _WD_LoadWait($sSession)
    Sleep(300)

    If Not _WaitUrlContains("/ordenes-suministro", 40000) Then
        ConsoleWrite("ERROR: No llegó a /ordenes-suministro tras login." & @CRLF)
        Return SetError(5, 0, 0)
    EndIf

    Local $url = _WD_Action($sSession, "url")
    If Not @error And StringInStr($url, "/login") Then
        ConsoleWrite("ERROR: Parece que siguió en /login. Revisa credenciales o captcha." & @CRLF)
        Return SetError(4, 0, 0)
    EndIf

    Return 1
EndFunc


; -------------------------
; BANDEJA REMISIONES: set REMID + Filtrar (Livewire)
; -------------------------
Func Bandeja_SetREMID($sSession, $sREMID)
    Local Const $xInput = "//input[@id='numeroRemision']"

    _WD_WaitElement($sSession, $_WD_LOCATOR_ByXPath, $xInput, 300, 20000)
    If @error Then Return SetError(1, 0, 0)

    Local $sSafe = U_JsEscape($sREMID)
    Local $sJS = _
        "var el=document.getElementById('numeroRemision');" & _
        "if(!el) return false;" & _
        "el.focus();" & _
        "el.value=""" & $sSafe & """;" & _
        "el.dispatchEvent(new Event('input',{bubbles:true}));" & _
        "el.dispatchEvent(new Event('change',{bubbles:true}));" & _
        "return true;"

    Local $ok = _WD_ExecuteScript($sSession, $sJS, Default, Default, $_WD_JSON_Value)
    If @error Or String($ok) <> "True" Then Return SetError(2, 0, 0)

    Sleep(150)
    Return 1
EndFunc


Func Bandeja_ClickFiltrar($sSession)
    Local $sJS = _
        "var btn=document.querySelector('button.btn--filtrar[type=""submit""]');" & _
        "if(!btn) btn=document.querySelector('button.btn--filtrar');" & _
        "if(!btn) return false;" & _
        "btn.click();" & _
        "return true;"

    Local $ok = _WD_ExecuteScript($sSession, $sJS, Default, Default, $_WD_JSON_Value)
    If @error Or String($ok) <> "True" Then Return SetError(1, 0, 0)

    Sleep(300)
    Return 1
EndFunc


Func Bandeja_FiltrarREMID($sSession, $sREMID)
    Local $iTry
    For $iTry = 1 To 3
        If Bandeja_SetREMID($sSession, $sREMID) <> 1 Then
            Sleep(800)
            ContinueLoop
        EndIf

        If Bandeja_ClickFiltrar($sSession) <> 1 Then
            Sleep(800)
            ContinueLoop
        EndIf

        ; Esperar que aparezca el REMID en la tabla
        Local $xHit = "//table[@id='tabla_bandeja_or']//*[normalize-space(.)='" & $sREMID & "']"
        _WD_WaitElement($sSession, $_WD_LOCATOR_ByXPath, $xHit, 300, 20000)
        If Not @error Then Return 1

        Sleep(900)
    Next
    Return SetError(9, 0, 0)
EndFunc


; -------------------------
; Click fila por REMID (JS)
; -------------------------
Func Bandeja_ClickRowByREMID_JS($sSession, $sREMID)
    Local $sSafe = U_JsEscape($sREMID)

    Local $sJS = _
        "var rem='" & $sSafe & "';" & _
        "var t=document.getElementById('tabla_bandeja_or');" & _
        "if(!t) return 'NO_TABLE';" & _
        "var rows=t.querySelectorAll('tbody tr');" & _
        "for(var i=0;i<rows.length;i++){" & _
        "  var td=rows[i].querySelector('td');" & _
        "  if(!td) continue;" & _
        "  var v=(td.textContent||'').trim();" & _
        "  if(v===rem){" & _
        "    rows[i].scrollIntoView({block:'center', inline:'nearest'});" & _
        "    rows[i].click();" & _
        "    return 'OK';" & _
        "  }" & _
        "}" & _
        "return 'NOT_FOUND';"

    Local $ret = _WD_ExecuteScript($sSession, $sJS, Default, Default, $_WD_JSON_Value)
    If @error Then Return SetError(1, 0, 0)

    If String($ret) <> "OK" Then
        ConsoleWrite("Bandeja_ClickRowByREMID_JS ret=" & String($ret) & @CRLF)
        Return SetError(2, 0, 0)
    EndIf

    Sleep(500)
    Return 1
EndFunc


Func Bandeja_WaitConsultaRemision($sSession, $iTimeoutMs = 20000)
    Local $t0 = TimerInit()
    While TimerDiff($t0) < $iTimeoutMs
        Local $u = _WD_Action($sSession, "url")
        If Not @error And StringInStr($u, "/ordenes-remision/consulta") Then Return 1
        Sleep(250)
    WEnd
    Return SetError(1, 0, 0)
EndFunc


; -------------------------
; CONSULTA: obtener href por label
; -------------------------
Func Consulta_GetHrefByLabel($sSession, $sLabelText)
    Local $safe = U_JsEscape($sLabelText)

    Local $js = _
        "var lbl='" & $safe & "';" & _
        "var labels=document.querySelectorAll('label');" & _
        "for(var i=0;i<labels.length;i++){" & _
        "  var t=(labels[i].textContent||'').trim();" & _
        "  if(t===lbl){" & _
        "    var box=labels[i].closest('div');" & _
        "    if(!box) box=labels[i].parentElement;" & _
        "    if(!box) return '';" & _
        "    var a=box.querySelector('a[href]');" & _
        "    if(!a) return '';" & _
        "    return a.getAttribute('href')||'';" & _
        "  }" & _
        "}" & _
        "return '';"

    Local $href = _WD_ExecuteScript($sSession, $js, Default, Default, $_WD_JSON_Value)
    If @error Then Return SetError(1, 0, "")

    $href = StringStripWS(String($href), 3)
    If $href = "" Then Return SetError(2, 0, "")

    Return $href
EndFunc


; ------------------------------------------------------------
; Guarda un PDF desde /ordenes-remision/consulta usando "Plan B"
; (usa TU mod_pdf.au3)
; Devuelve: $sFullPath si OK, "" si falla (SetError)
; ------------------------------------------------------------
Func Remision_SavePdfFromConsulta($sSession, $sDownloadDir, $sLabelText, $sFileNameFinal, $iTimeoutMs = 90000)

    ; 1) href desde el bloque por label
    Local $href = Consulta_GetHrefByLabel($sSession, $sLabelText)
    If @error Or $href = "" Then
        ConsoleWrite("Remision_SavePdfFromConsulta: NO encontré href para label=" & $sLabelText & @CRLF)
        Return SetError(10, @error, "")
    EndIf

    ; 2) Normalizar nombre
    Local $name = StringStripWS($sFileNameFinal & "", 3)
    If $name = "" Then
        ConsoleWrite("Remision_SavePdfFromConsulta: nombre final vacío (label=" & $sLabelText & ")." & @CRLF)
        Return SetError(20, 0, "")
    EndIf

    ; si no trae extensión, poner .pdf
    If Not StringRegExp($name, "\.(pdf)$", 1) And Not StringRegExp($name, "\.(PDF)$", 1) Then
        $name &= ".pdf"
    EndIf

    ; evitar doble extensión tipo .PDF.pdf
    While StringRegExp($name, "\.(pdf|PDF)\.(pdf|PDF)$")
        $name = StringRegExpReplace($name, "\.(pdf|PDF)$", "")
    WEnd

    ; limpiar chars inválidos Windows
    $name = StringRegExpReplace($name, '[\\/:*?"<>|]', "_")

    Local $sFullPath = $sDownloadDir & "\" & $name

    ; borrar previo para evitar diálogo de reemplazo
    If FileExists($sFullPath) Then FileDelete($sFullPath)

    ; 3) PLAN B real (de tu mod_pdf.au3): visor + Ctrl+S + Guardar como
 Local $ok = PDF_OpenViewerAndSave_PlanB($sSession, $href, $sFullPath, $iTimeoutMs)

    If Not $ok Then
        ConsoleWrite("Remision_SavePdfFromConsulta: FALLÓ Plan B. @error=" & @error & " @extended=" & @extended & @CRLF)
        Return SetError(30, @error, "")
    EndIf

    ConsoleWrite("PDF guardado: " & $sFullPath & @CRLF)
    Return $sFullPath
EndFunc


Func U_JsEscape($s)
    Local $t = $s
    $t = StringReplace($t, "\", "\\")
    $t = StringReplace($t, """", "\""")
    $t = StringReplace($t, @CRLF, "\n")
    $t = StringReplace($t, @LF, "\n")
    $t = StringReplace($t, @CR, "\n")
    Return $t
EndFunc


Func _End()
    If $gSession <> "" Then _WD_DeleteSession($gSession)
    _WD_Shutdown()
EndFunc
