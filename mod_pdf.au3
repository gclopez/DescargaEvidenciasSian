; =========================================================
; mod_pdf.au3  (VERSION LIMPIA - SAME TAB)
; Plan B:
; - Navega al visor PDF en la MISMA pestaña (evita handles/switch)
; - Activar ventana con click (300,300)
; - Ctrl+S -> diálogo "Guardar como"
; - Escribir ruta completa y Enter
; - Confirmar reemplazo si aparece
; - Esperar existencia del archivo
; - Regresar a URL anterior (consulta)
; =========================================================

#include-once

#include <File.au3>

#include "wd\wd_core.au3"
#include "wd\wd_helper.au3"

Global $gPDF_LogEnabled = True

Func PDF_Log($sMsg)
    If $gPDF_LogEnabled Then
        ConsoleWrite("[PDF] " & $sMsg & @CRLF)
    EndIf
EndFunc

; -----------------------------
; Activar Chrome y click en coordenadas (relativas a pantalla)
; -----------------------------
Func PDF__ActivateChromeAndClick($iX = 300, $iY = 300)
    Local $h = 0

    If WinExists("[CLASS:Chrome_WidgetWin_1]") Then
        $h = WinGetHandle("[CLASS:Chrome_WidgetWin_1]")
    ElseIf WinExists("[CLASS:Chrome_WidgetWin_0]") Then
        $h = WinGetHandle("[CLASS:Chrome_WidgetWin_0]")
    EndIf

    If $h = 0 Then
        PDF_Log("No encontré ventana Chrome_WidgetWin_1/0")
        Return SetError(1, 0, False)
    EndIf

    WinActivate($h)
    If Not WinWaitActive($h, "", 3) Then
        PDF_Log("No pude activar Chrome")
        Return SetError(2, 0, False)
    EndIf

    MouseClick("left", $iX, $iY, 1, 0)
    Sleep(150)

    PDF_Log("Chrome activado + click (" & $iX & "," & $iY & ")")
    Return True
EndFunc

; -----------------------------
; Espera dialog "Guardar como"
; (Win11 puede ser "Guardar como" o "Save As" si el sistema está en inglés)
; -----------------------------
Func PDF__WaitSaveAsDialog($iTimeoutMs = 20000)
    Local $t0 = TimerInit()
    While TimerDiff($t0) < $iTimeoutMs
        Local $hDlg = WinGetHandle("[CLASS:#32770;TITLE:Guardar como]")
        If $hDlg <> "" And WinExists($hDlg) Then
            WinActivate($hDlg)
            WinWaitActive($hDlg, "", 2)
            PDF_Log("Detectado diálogo 'Guardar como'")
            Return $hDlg
        EndIf

        $hDlg = WinGetHandle("[CLASS:#32770;TITLE:Save As]")
        If $hDlg <> "" And WinExists($hDlg) Then
            WinActivate($hDlg)
            WinWaitActive($hDlg, "", 2)
            PDF_Log("Detectado diálogo 'Save As'")
            Return $hDlg
        EndIf

        Sleep(200)
    WEnd

    PDF_Log("Timeout esperando diálogo Guardar como / Save As")
    Return SetError(1, 0, 0)
EndFunc

; -----------------------------
; Escribir ruta y guardar
; -----------------------------
Func PDF__FillAndSaveDialog($hDlg, $sFullPath)
    If $hDlg = 0 Then Return SetError(1, 0, False)

    Local $ok = False

    ; Intentar varios Edit (Win11 suele ser Edit1)
    If ControlFocus($hDlg, "", "Edit1") Then
        ControlSetText($hDlg, "", "Edit1", $sFullPath)
        $ok = True
    ElseIf ControlFocus($hDlg, "", "Edit2") Then
        ControlSetText($hDlg, "", "Edit2", $sFullPath)
        $ok = True
    ElseIf ControlFocus($hDlg, "", "Edit3") Then
        ControlSetText($hDlg, "", "Edit3", $sFullPath)
        $ok = True
    EndIf

    If Not $ok Then
        PDF_Log("No pude enfocar Edit1/2/3 en Guardar como")
        Return SetError(2, 0, False)
    EndIf

    Sleep(250)
    PDF_Log("Ruta seteada en Guardar como: " & $sFullPath)

    ; Guardar
    Send("{ENTER}")
    Sleep(500)

    ; Confirmación reemplazo si aparece (título varía)
    ; Buscamos cualquier #32770 activo y clic en Button1
    Local $hConfirm = WinGetHandle("[CLASS:#32770]")
    If $hConfirm <> "" And WinExists($hConfirm) Then
        ; Ojo: puede ser otra ventana, así que checamos que esté arriba
        If WinActive($hConfirm) Then
            ControlClick($hConfirm, "", "Button1")
            PDF_Log("Confirmación detectada -> clic Button1 (reemplazo)")
            Sleep(350)
        EndIf
    EndIf

    Return True
EndFunc

; -----------------------------
; Espera a que exista el archivo final
; -----------------------------
Func PDF__WaitFileExists($sPath, $iTimeoutMs = 60000)
    Local $t0 = TimerInit()
    While TimerDiff($t0) < $iTimeoutMs
        If FileExists($sPath) Then
            PDF_Log("Archivo existe: " & $sPath)
            Return True
        EndIf
        Sleep(250)
    WEnd

    PDF_Log("Timeout esperando existencia del archivo: " & $sPath)
    Return SetError(1, 0, False)
EndFunc

; =========================================================
; FUNCIÓN PRINCIPAL PLAN B (SAME TAB)
; =========================================================
Func PDF_OpenViewerAndSave_PlanB($sSession, $sHref, $sFullPath, $iTimeoutMs = 90000)

    PDF_Log("PLAN B SAME-TAB iniciar. href=" & $sHref)
    PDF_Log("Destino final=" & $sFullPath)

    ; limpiar previo
    If FileExists($sFullPath) Then
        FileDelete($sFullPath)
        PDF_Log("Borré archivo existente: " & $sFullPath)
    EndIf

    ; Guardar URL actual para regresar
    Local $urlBack = _WD_Action($sSession, "url")
    If @error Or $urlBack = "" Then
        PDF_Log("No pude obtener URL actual para volver")
        Return SetError(1, 0, False)
    EndIf

    ; 1) Navegar al visor PDF en misma pestaña
    _WD_Navigate($sSession, $sHref)
    _WD_LoadWait($sSession)
    Sleep(1200)

    ; 2) Click para foco
    If Not PDF__ActivateChromeAndClick(300, 300) Then
        PDF_Log("No pude activar chrome/click")
        _WD_Navigate($sSession, $urlBack)
        _WD_LoadWait($sSession)
        Return SetError(11, @error, False)
    EndIf

    ; 3) Ctrl+S
    Sleep(300)
    Send("^s")
    PDF_Log("Envié Ctrl+S")
    Sleep(500)

    ; 4) Guardar como
    Local $hDlg = PDF__WaitSaveAsDialog(20000)
    If @error Or $hDlg = 0 Then
        PDF_Log("No apareció Guardar como / Save As")
        _WD_Navigate($sSession, $urlBack)
        _WD_LoadWait($sSession)
        Return SetError(12, 0, False)
    EndIf

    ; 5) escribir ruta y guardar
    If Not PDF__FillAndSaveDialog($hDlg, $sFullPath) Then
        PDF_Log("Falló fill+save en Guardar como")
        _WD_Navigate($sSession, $urlBack)
        _WD_LoadWait($sSession)
        Return SetError(13, @error, False)
    EndIf

    ; 6) esperar existencia del archivo
    If Not PDF__WaitFileExists($sFullPath, $iTimeoutMs) Then
        PDF_Log("No apareció el archivo final")
        _WD_Navigate($sSession, $urlBack)
        _WD_LoadWait($sSession)
        Return SetError(14, @error, False)
    EndIf

    ; 7) regresar a consulta
    _WD_Navigate($sSession, $urlBack)
    _WD_LoadWait($sSession)
    Sleep(500)

    PDF_Log("PLAN B OK. Guardado=" & $sFullPath)
    Return True
EndFunc
