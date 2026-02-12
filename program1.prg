CLEAR ALL
CLEAR PROGRAM
RELEASE ALL

* 1. MAXIMIZE THE MAIN VFP BACKGROUND SCREEN
_SCREEN.WindowState = 2   

SET SAFETY OFF
SET MULTILOCKS ON
CLOSE DATABASES ALL
SET PROCEDURE TO (SYS(16)) ADDITIVE

PUBLIC oForm
oForm = CREATEOBJECT("EmpManagerForm")
oForm.Show()
READ EVENTS

*-------------------------------------------------------------------------
* MAIN FORM
*-------------------------------------------------------------------------
DEFINE CLASS EmpManagerForm AS Form
    Caption = "eHRMS Manager"
    
    * 2. SET FORM TO MAXIMIZED DEFAULT
    WindowState = 2  
    
    * Standard dimensions (used if user restores/un-maximizes window)
    Width = 1200
    Height = 650
    MinWidth = 900    
    MinHeight = 600
    AutoCenter = .T.
    BackColor = RGB(255, 255, 255)
    FontName = "Segoe UI"
    FontSize = 9
    Themes = .T.

    *-- SQL Credentials
    cServer = "SERVER_NAME"
    cDatabase = "DATABASE_NAME"
    cUser = "USERNAME"
    cPass = "USER_PASSWORD" 

    *-- UI ELEMENTS
    * Header stretches horizontally (Anchor = 10: Left + Right)
    ADD OBJECT cntHeader AS Container WITH ;
        Top = 0, Left = 0, Width = 1200, Height = 70, ;
        BackColor = RGB(0, 122, 204), BorderWidth = 0, Anchor = 10

    ADD OBJECT lblTitle AS Label WITH ;
        Caption = "Employee Manager", ;
        FontName = "Segoe UI Light", FontSize = 20, ;
        ForeColor = RGB(255, 255, 255), BackStyle = 0, ;
        Top = 15, Left = 20, AutoSize = .T., Anchor = 0

    ADD OBJECT lblInput AS Label WITH ;
        Caption = "1. Enter Badges:", ;
        FontName = "Segoe UI Semibold", FontSize = 10, ;
        Top = 90, Left = 20, AutoSize = .T., Anchor = 0

    * Input Box stretches vertically (Anchor = 7: Top + Left + Bottom)
    ADD OBJECT edtBadges AS EditBox WITH ;
        Top = 115, Left = 20, Width = 150, Height = 450, ;
        FontName = "Consolas", FontSize = 10, Anchor = 7

    * Buttons stick to bottom (Anchor = 6: Left + Bottom)
    ADD OBJECT btnSearch AS CommandButton WITH ;
        Caption = "LOAD DATA >>", ;
        Top = 580, Left = 20, Width = 150, Height = 40, ;
        FontName = "Segoe UI", FontSize = 10, FontBold = .T., ;
        BackColor = RGB(240, 240, 240), Anchor = 6

    ADD OBJECT lblGrid AS Label WITH ;
        Caption = "2. Edit Data:", ;
        FontName = "Segoe UI Semibold", FontSize = 10, ;
        Top = 90, Left = 190, AutoSize = .T., Anchor = 0

    * Grid stretches all directions (Anchor = 15: Top + Left + Bottom + Right)
    ADD OBJECT grdResults AS Grid WITH ;
        Top = 115, Left = 190, Width = 980, Height = 450, ;
        Anchor = 15, DeleteMark = .F., RecordMark = .F., ;
        HeaderHeight = 30, RowHeight = 28, ;
        FontName = "Segoe UI", FontSize = 10, ;
        GridLines = 3, ScrollBars = 3

    * Update button sticks to bottom (Anchor = 6)
    ADD OBJECT btnUpdate AS CommandButton WITH ;
        Caption = "SAVE ALL CHANGES", ;
        Top = 580, Left = 190, Width = 300, Height = 40, ;
        FontName = "Segoe UI", FontSize = 10, FontBold = .T., ;
        BackColor = RGB(0, 128, 0), ForeColor = RGB(255,255,255), ;
        Anchor = 6, Enabled = .F.

    * Exit button sticks to bottom right (Anchor = 12: Right + Bottom)
    ADD OBJECT btnExit AS CommandButton WITH ;
        Caption = "EXIT", ;
        Top = 580, Left = 1020, Width = 150, Height = 40, ;
        FontName = "Segoe UI", FontSize = 10, FontBold = .T., ;
        BackColor = RGB(250, 0, 0), ForeColor = 0, ;
        Anchor = 12

    PROCEDURE Init
        LOCAL lcLogoPath
        lcLogoPath = "I:\PayIT\Employees Manager\CCC.png"
        IF FILE(lcLogoPath)
            ThisForm.AddObject("imgLogo", "Image")
            WITH ThisForm.imgLogo
                .Picture = lcLogoPath
                .Left = 15       
                .Height = 70
                .Width = 70      
                .Stretch = 1     
                .Visible = .T.
                .Anchor = 0      
            ENDWITH
            ThisForm.lblTitle.Left = 80
        ENDIF
    ENDPROC

    PROCEDURE Destroy
        CLEAR EVENTS
    ENDPROC

    PROCEDURE btnSearch.Click
        ThisForm.DoSearch()
    ENDPROC

    PROCEDURE btnUpdate.Click
        ThisForm.DoUpdateSQL()
    ENDPROC

    PROCEDURE btnExit.Click
        IF MESSAGEBOX("Are you sure you want to exit?", 36, "Confirm Exit") = 6
            ThisForm.Release()
        ENDIF
    ENDPROC

    *---------------------------------------------------------------------
    * LOAD DATA
    *---------------------------------------------------------------------
    PROCEDURE DoSearch
        LOCAL lcBadges, laBadges[1], lnCount, i, lcBadgeList
        LOCAL lnHandle, lcConnString, lcSQL, lcSQL_Ref, lnResult
        
        lcBadgeList = ""
        lcBadges = ALLTRIM(ThisForm.edtBadges.Value)
        
        IF EMPTY(lcBadges)
            MESSAGEBOX("Please enter badges.", 48, "Input")
            RETURN
        ENDIF

        lnCount = ALINES(laBadges, lcBadges, 1, ",", CHR(13), CHR(10))
        FOR i = 1 TO lnCount
            IF !EMPTY(laBadges[i])
                lcBadgeList = lcBadgeList + "'" + ALLTRIM(laBadges[i]) + "',"
            ENDIF
        ENDFOR
        
        IF LEN(lcBadgeList) > 0
            lcBadgeList = LEFT(lcBadgeList, LEN(lcBadgeList)-1)
        ELSE
            RETURN
        ENDIF

        lcConnString = "Driver={SQL Server};Server=" + ThisForm.cServer + ;
                        ";Database=" + ThisForm.cDatabase + ;
                        ";Uid=" + ThisForm.cUser + ";Pwd=" + ThisForm.cPass + ";"

        WAIT WINDOW "Loading Data..." NOWAIT
        lnHandle = SQLSTRINGCONNECT(lcConnString)

        IF lnHandle < 0
            WAIT CLEAR
            MESSAGEBOX("Connection Failed.", 16, "Error")
            RETURN
        ENDIF

        * 1. Get Session References
        TEXT TO lcSQL_Ref TEXTMERGE NOSHOW
            SELECT S.cSession, B.cBook
            FROM [Reference].[dbo].[HR_rfPySession] S
            INNER JOIN [Reference].[dbo].[HR_RfPyBook] B ON S.iBookID = B.iBookID
            ORDER BY S.cSession
        ENDTEXT
        SQLEXEC(lnHandle, lcSQL_Ref, "curRefSessions")

        * 2. Get Employee Data
        TEXT TO lcSQL TEXTMERGE NOSHOW
            SELECT 
                E.cBadge,
                E.cDocName,
                E.iEmpID,
                E.cBook,
                ISNULL(E.lPayrollActive, 0) as lPayrollActive,
                ISNULL(E.lCash, 0) as lCash,
                ISNULL(E.iBankCode, 0) as iBankCode,
                ISNULL(E.iBankBranch, 0) as iBankBranch,
                ISNULL(E.cAccountNo, '') as cAccountNo,
                ISNULL(H.rAmount, 0) as Amount,
                (SELECT TOP 1 iOverTimeCategoryID 
                 FROM [eHRMS_RasElHekma].[dbo].[HR_PaEmpHistHead] HH 
                 WHERE HH.iEmpId = E.iEmpId 
                 ORDER BY HH.dCreated DESC) as iOverTimeCategoryID
            FROM [eHRMS_RasElHekma].[dbo].[HR_Employee] E
            LEFT JOIN [eHRMS_RasElHekma].[dbo].[HR_PaEmpHistDetail] H 
                ON E.iEmpID = H.iEmpID
            WHERE E.ibadge IN (<<lcBadgeList>>)
        ENDTEXT

        lnResult = SQLEXEC(lnHandle, lcSQL, "curRaw")
        SQLDISCONNECT(lnHandle)
        WAIT CLEAR
        
        IF lnResult > 0
            SELECT cBadge, ;
                   cDocName, ;
                   CAST("" AS C(50)) as cSession, ;
                   cBook, ;
                   CAST(lPayrollActive as L) as lActiveBool, ;
                   CAST(lCash as L) as lCashBool, ;
                   CAST(Amount as N(12,2)) as Amount, ;
                   iBankCode, ;
                   iBankBranch, ;
                   cAccountNo, ;
                   iEmpID, ;
                   iOverTimeCategoryID ;
            FROM curRaw ;
            INTO CURSOR curGrid READWRITE

            CURSORSETPROP("Buffering", 5, "curGrid") 

            WITH ThisForm.grdResults
                .RecordSource = "curGrid"
                .ColumnCount = 8  && <--- INCREASED TO 8
                
                * --- 1. NEW INDEX COLUMN ---
                .Columns(1).Header1.Caption = "#"
                .Columns(1).Width = 40
                .Columns(1).ControlSource = "RECNO('curGrid')"  && <--- GENERATES 1, 2, 3
                .Columns(1).ReadOnly = .T.
                .Columns(1).Alignment = 2  && Center align

                * --- 2. BADGE ---
                .Columns(2).Header1.Caption = "Badge"
                .Columns(2).Width = 70
                .Columns(2).ControlSource = "curGrid.cBadge"
                .Columns(2).ReadOnly = .T.
                
                * --- 3. NAME ---
                .Columns(3).Header1.Caption = "Name"
                .Columns(3).Width = 200
                .Columns(3).ControlSource = "curGrid.cDocName"
                .Columns(3).ReadOnly = .T.

                * --- 4. TRANSFER TO (GREEN) ---
                .Columns(4).Header1.Caption = "Transfer To"
                .Columns(4).Width = 100
                .Columns(4).ControlSource = "curGrid.cSession"
                .Columns(4).Sparse = .F.
                .Columns(4).BackColor = RGB(225, 255, 225) 
                .Columns(4).RemoveObject("Text1")
                .Columns(4).AddObject("cmbSession", "SessionCombo")
                .Columns(4).CurrentControl = "cmbSession"
                .Columns(4).cmbSession.Visible = .T.

                * --- 5. BOOK ---
                .Columns(5).Header1.Caption = "Book"
                .Columns(5).Width = 100
                .Columns(5).ControlSource = "curGrid.cBook"
                .Columns(5).ReadOnly = .T.
                .Columns(5).Visible = .F.  
                .Columns(5).Width = 0

                * --- 6. ACTIVE (GREEN) ---
                .Columns(6).Header1.Caption = "Active"
                .Columns(6).Width = 60
                .Columns(6).Sparse = .F.
                .Columns(6).BackColor = RGB(225, 255, 225) 
                .Columns(6).RemoveObject("Text1")
                .Columns(6).AddObject("cntActive", "cntCenterCheck")
                .Columns(6).CurrentControl = "cntActive"
                .Columns(6).cntActive.Visible = .T.
                .Columns(6).cntActive.chk.ControlSource = "curGrid.lActiveBool"

                * --- 7. CASH (GREEN) ---
                .Columns(7).Header1.Caption = "Cash"
                .Columns(7).Width = 60
                .Columns(7).Sparse = .F.
                .Columns(7).BackColor = RGB(225, 255, 225) 
                .Columns(7).RemoveObject("Text1")
                .Columns(7).AddObject("cntCash", "cntCashCheck")
                .Columns(7).CurrentControl = "cntCash"
                .Columns(7).cntCash.Visible = .T.
                .Columns(7).cntCash.chk.ControlSource = "curGrid.lCashBool"
                
                * --- 8. AMOUNT (GREEN) ---
                .Columns(8).Header1.Caption = "Amount"
                .Columns(8).Width = 120
                .Columns(8).Sparse = .F.
                .Columns(8).ControlSource = ""  
                .Columns(8).BackColor = RGB(225, 255, 225) 
                .Columns(8).RemoveObject("Text1")
                .Columns(8).AddObject("cntAmt", "cntAmountMask")
                .Columns(8).CurrentControl = "cntAmt"
                .Columns(8).cntAmt.Visible = .T.

                .Refresh()
            ENDWITH
            ThisForm.btnUpdate.Enabled = .T.
        ELSE
            MESSAGEBOX("No records found.", 64, "Info")
        ENDIF
    ENDPROC

    *---------------------------------------------------------------------
    * UPDATE LOGIC (Use OLD Session if Empty)
    *---------------------------------------------------------------------

    PROCEDURE DoUpdateSQL
        LOCAL lnHandle, lcConnString, lcSQL_Fetch, lcSQL_Update, lcSQL_Fix
        LOCAL lcEmpList, nChanges, llRowChanged
        LOCAL nEmpID, nNewAmount, nActive, nCash, nBank, nBranch, cAcc, cSes, nOTCat
        
        * 1. FORCE GRID TO COMMIT PENDING EDITS
        ThisForm.grdResults.SetFocus()
        
        * 2. PREPARE TO CONNECT
        lcConnString = "Driver={SQL Server};Server=" + ThisForm.cServer + ;
                        ";Database=" + ThisForm.cDatabase + ;
                        ";Uid=" + ThisForm.cUser + ";Pwd=" + ThisForm.cPass + ";"

        lnHandle = SQLSTRINGCONNECT(lcConnString)
        IF lnHandle < 0
            MESSAGEBOX("Connection Failed.", 16, "Error")
            RETURN
        ENDIF

        WAIT WINDOW "Verifying Data..." NOWAIT

        * 3. BUILD LIST OF IDs TO FETCH FRESH DATA
        lcEmpList = ""
        SELECT curGrid
        SCAN
            lcEmpList = lcEmpList + TRANSFORM(iEmpID) + ","
        ENDSCAN
        
        IF EMPTY(lcEmpList)
            SQLDISCONNECT(lnHandle)
            RETURN
        ENDIF
        lcEmpList = LEFT(lcEmpList, LEN(lcEmpList)-1) && Remove trailing comma

        * 4. FETCH FRESH DATA FROM SQL (Live Comparison)
        TEXT TO lcSQL_Fetch TEXTMERGE NOSHOW
            SELECT 
                E.iEmpID,
                ISNULL(E.lPayrollActive, 0) as lPayrollActive,
                ISNULL(E.lCash, 0) as lCash,
                ISNULL(E.iBankCode, 0) as iBankCode,
                ISNULL(E.iBankBranch, 0) as iBankBranch,
                ISNULL(E.cAccountNo, '') as cAccountNo,
                ISNULL(E.cSession, '') as cSession,
                ISNULL(H.rAmount, 0) as Amount
            FROM [eHRMS_RasElHekma].[dbo].[HR_Employee] E
            LEFT JOIN [eHRMS_RasElHekma].[dbo].[HR_PaEmpHistDetail] H 
                ON E.iEmpID = H.iEmpID
            WHERE E.iEmpID IN (<<lcEmpList>>)
        ENDTEXT

        IF SQLEXEC(lnHandle, lcSQL_Fetch, "curLiveSQL") < 0
            MESSAGEBOX("Failed to verify live data.", 16, "Error")
            SQLDISCONNECT(lnHandle)
            RETURN
        ENDIF

        * Index the live data for fast lookup
        SELECT curLiveSQL
        INDEX ON iEmpID TAG idxID

        * 5. COMPARE GRID vs LIVE SQL
        nChanges = 0
        lcChangedIDs = ","

        SELECT curGrid
        SCAN
            nEmpID = curGrid.iEmpID
            llRowChanged = .F.
            
            IF SEEK(nEmpID, "curLiveSQL", "idxID")
                
                * --- FIX: Normalize both sides to Numbers (1 or 0) ---
                * This prevents Type Mismatch errors if SQL sends Logical and Grid sends Number
                
                LOCAL nGridActive, nSqlActive
                nGridActive = IIF(curGrid.lActiveBool, 1, 0)
                * Handle SQL side: If it's Logical (.T.), make it 1. If it's already 1, keep it 1.
                nSqlActive  = IIF(curLiveSQL.lPayrollActive, 1, 0)
                
                IF nGridActive <> nSqlActive
                    llRowChanged = .T.
                ENDIF
                
                LOCAL nGridCash, nSqlCash
                nGridCash = IIF(curGrid.lCashBool, 1, 0)
                nSqlCash  = IIF(curLiveSQL.lCash, 1, 0)
                
                IF nGridCash <> nSqlCash
                    llRowChanged = .T.
                ENDIF
                
                * --- Compare Amount ---
                IF (curGrid.Amount <> curLiveSQL.Amount)
                    llRowChanged = .T.
                ENDIF
                
                * --- Compare Bank Details ---
                * Use NVL() to handle potential NULLs safely
                IF (curGrid.iBankCode <> NVL(curLiveSQL.iBankCode, 0)) OR ;
                   (curGrid.iBankBranch <> NVL(curLiveSQL.iBankBranch, 0)) OR ;
                   (ALLTRIM(curGrid.cAccountNo) <> ALLTRIM(NVL(curLiveSQL.cAccountNo, '')))
                    llRowChanged = .T.
                ENDIF
                
                * --- Compare Session ---
                IF !EMPTY(curGrid.cSession) AND (ALLTRIM(curGrid.cSession) <> ALLTRIM(NVL(curLiveSQL.cSession, '')))
                    llRowChanged = .T.
                ENDIF
            ENDIF

            IF llRowChanged
                nChanges = nChanges + 1
                lcChangedIDs = lcChangedIDs + TRANSFORM(nEmpID) + ","
            ENDIF
        ENDSCAN

        * 6. THE CONDITION YOU REQUESTED
        IF nChanges = 0
            SQLDISCONNECT(lnHandle)
            WAIT CLEAR
            MESSAGEBOX("No Data Changed", 64, "Info")
            RETURN
        ENDIF

        * 7. PERFORM UPDATES (Only on changed rows)
        IF MESSAGEBOX("Are you sure from changes ?", 36, "Confirm") = 7
            SQLDISCONNECT(lnHandle)
            RETURN
        ENDIF
        
        WAIT WINDOW "Updating Database..." NOWAIT
        
        SELECT curGrid
        SCAN
            * Only update rows we marked as changed
            IF AT("," + TRANSFORM(curGrid.iEmpID) + ",", lcChangedIDs) > 0
                
                nEmpID     = curGrid.iEmpID
                nActive    = IIF(curGrid.lActiveBool, 1, 0)
                nCash      = IIF(curGrid.lCashBool, 1, 0)
                nBank      = curGrid.iBankCode
                nBranch    = curGrid.iBankBranch
                cAcc       = ALLTRIM(curGrid.cAccountNo)
                cSes       = ALLTRIM(curGrid.cSession)
                nNewAmount = curGrid.Amount
                nOTCat     = curGrid.iOverTimeCategoryID

                * A. Update Employee Table
                TEXT TO lcSQL_Update TEXTMERGE NOSHOW
                    UPDATE [eHRMS_RasElHekma].[dbo].[HR_Employee]
                    SET lPayrollActive = ?nActive,
                        lCash = ?nCash,
                        iBankCode = ?nBank,
                        iBankBranch = ?nBranch,
                        cAccountNo = ?cAcc,
                        cSession = CASE WHEN ?cSes = '' THEN cSession ELSE ?cSes END
                    WHERE iEmpID = ?nEmpID
                ENDTEXT
                SQLEXEC(lnHandle, lcSQL_Update)

                * B. Fix History Header (if needed)
                TEXT TO lcSQL_Fix TEXTMERGE NOSHOW
                   UPDATE T SET iOverTimeCategoryID = ?nOTCat
                   FROM (SELECT TOP 1 iOverTimeCategoryID FROM [eHRMS_RasElHekma].[dbo].[HR_PaEmpHistHead]
                         WHERE iEmpId = ?nEmpID ORDER BY dCreated DESC) T
                   WHERE T.iOverTimeCategoryID IS NULL 
                ENDTEXT
                SQLEXEC(lnHandle, lcSQL_Fix)

                * C. Update Amount
                TEXT TO lcSQL_Update TEXTMERGE NOSHOW
                    UPDATE [eHRMS_RasElHekma].[dbo].[HR_PaEmpHistDetail]
                    SET rAmount = ?nNewAmount 
                    WHERE iEmpID = ?nEmpID
                ENDTEXT
                SQLEXEC(lnHandle, lcSQL_Update)
                
                * Reset session UI to empty after save
                REPLACE cSession WITH "" IN curGrid
            ENDIF
        ENDSCAN

        SQLDISCONNECT(lnHandle)
        WAIT CLEAR
        
        ThisForm.grdResults.Refresh()
MESSAGEBOX("Updated Successfully", 64, "Success")    
ENDPROC
ENDDEFINE

*-------------------------------------------------------------------------
* CUSTOM CLASSES (Corrected Syntax)
*-------------------------------------------------------------------------
DEFINE CLASS SessionCombo AS ComboBox
    Style = 2  
    RowSourceType = 3 
    RowSource = "SELECT cSession FROM curRefSessions WHERE cBook = curGrid.cBook INTO CURSOR curDynList"
    BackColor = RGB(225, 255, 225)  
    
    PROCEDURE GotFocus
        This.Requery()
    ENDPROC
ENDDEFINE

DEFINE CLASS cntCenterCheck AS Container
    BackStyle = 0
    BorderWidth = 0
    Width = 100
    Height = 25
    
    ADD OBJECT chk AS Checkbox WITH Caption="", Width=13, Height=13, BackStyle=0, Visible=.T.
    
    PROCEDURE Init
        This.Resize()
    ENDPROC
    
    PROCEDURE Resize
        This.chk.Left = (This.Parent.Width - This.chk.Width) / 2
        This.chk.Top  = (This.Parent.Parent.RowHeight - This.chk.Height) / 2
    ENDPROC
ENDDEFINE

DEFINE CLASS cntAmountMask AS Container
    Width = 120
    Height = 25
    BackStyle = 0
    BorderWidth = 0
    
    * Update BackColor here to match the Grid Column Green (225, 255, 225)
    ADD OBJECT lblMask AS Label WITH ;
        Caption = "******", Width = 70, Height = 20, Left = 5, Top = 3, ;
        BackStyle = 1, ;
        BackColor = RGB(225, 255, 225), ;  && <--- UPDATED
        Alignment = 2

    * Update BackColor here so the edit box is also Green
    ADD OBJECT txtAmt AS TextBox WITH ;
        Width = 70, Height = 20, Left = 5, Top = 3, Visible = .F., ;
        ControlSource = "curGrid.Amount", ;
        InputMask = "999,999,999.99", ;
        SelectOnEntry = .T., ;
        BackColor = RGB(225, 255, 225)     && <--- UPDATED

    ADD OBJECT btnToggle AS CommandButton WITH ;
        Caption = "Show", Width = 40, Height = 20, Left = 80, Top = 2, ;
        FontName = "Segoe UI", FontSize = 8
    
    PROCEDURE btnToggle.Click
        IF This.Parent.txtAmt.Visible
            This.Parent.txtAmt.Visible = .F.
            This.Parent.lblMask.Visible = .T.
            This.Caption = "Show"
        ELSE
            This.Parent.lblMask.Visible = .F.
            This.Parent.txtAmt.Visible = .T.
            This.Parent.txtAmt.SetFocus()
            This.Caption = "Hide"
        ENDIF
    ENDPROC
ENDDEFINE

DEFINE CLASS cntCashCheck AS Container
    BackStyle = 0
    BorderWidth = 0
    Width = 100
    Height = 25
    
    ADD OBJECT chk AS Checkbox WITH Caption="", Width=13, Height=13, BackStyle=0, Visible=.T.
    
    PROCEDURE Init
        This.Resize()
    ENDPROC
    
    PROCEDURE Resize
        This.chk.Left = (This.Parent.Width - This.chk.Width) / 2
        This.chk.Top  = (This.Parent.Parent.RowHeight - This.chk.Height) / 2
    ENDPROC
    
  PROCEDURE chk.InteractiveChange
        IF This.Value = .F.
            LOCAL oBankForm, lnBank, lnBranch, lcAcc
            
            * 1. Open the form
            oBankForm = CREATEOBJECT("BankDetailsForm")
            oBankForm.Show(1)
            
            IF oBankForm.lSaved
                * 2. Extract values to local variables FIRST (Safest method)
                lnBank    = oBankForm.nCode
                lnBranch = oBankForm.nBranch
                lcAcc    = oBankForm.cAcc
                
                * 3. Select the Grid Cursor explicitly
                SELECT curGrid
                
                * 4. Update using the variables (Clean separate lines)
                REPLACE iBankCode   WITH m.lnBank
                REPLACE iBankBranch WITH m.lnBranch
                REPLACE cAccountNo  WITH m.lcAcc
                
                * 5. Refresh Grid to show changes
                This.Parent.Parent.Refresh()
            ENDIF
            
            * 6. Release the form object
            oBankForm.Release()
        ENDIF
    ENDPROC
ENDDEFINE

DEFINE CLASS BankDetailsForm AS Form
    Caption = "Select Bank & Branch"
    Width = 450
    Height = 300
    AutoCenter = .T.
    WindowType = 1   && Modal
    BorderStyle = 2
    
    lSaved = .F.
    nCode = 0
    nBranch = 0
    cAcc = ""
    
    * UI Elements
    ADD OBJECT lbl1 AS Label WITH Caption="1. Select Bank:", Top=30, Left=30, AutoSize=.T.
    ADD OBJECT cmbBank AS ComboBox WITH Top=30, Left=150, Width=250, Style=2, BoundColumn=2, BoundTo=.T.
    ADD OBJECT lbl2 AS Label WITH Caption="2. Select Branch:", Top=80, Left=30, AutoSize=.T.
    ADD OBJECT cmbBranch AS ComboBox WITH Top=80, Left=150, Width=250, Style=2, BoundColumn=2, BoundTo=.T., Enabled=.F.
    ADD OBJECT lbl3 AS Label WITH Caption="3. Account No:", Top=130, Left=30, AutoSize=.T.
    ADD OBJECT txtAcc AS TextBox WITH Top=130, Left=150, Width=250, MaxLength=20
    ADD OBJECT btnSave AS CommandButton WITH Caption="SAVE", Top=220, Left=100, Width=100, Height=35, BackColor=RGB(0,255,0), ForeColor=0
    ADD OBJECT btnCancel AS CommandButton WITH Caption="Cancel", Top=220, Left=250, Width=100, Height=35

    * --- FIX: Move SQL to Load to prevent object creation errors ---
    PROCEDURE Load
        LOCAL lnH
        * Create empty cursors first so ComboBoxes don't crash if SQL fails
        CREATE CURSOR curBanks (cDesc C(50), iBankCode I)
        CREATE CURSOR curBranches (cBranchDesc C(50), iBranchCode I)
        
        lnH = SQLSTRINGCONNECT("Driver={SQL Server};Server=SERVER_NAME;Database=DATABASE_NAME;Uid=USERNAME;Pwd=USER_PASSWORD;")
        IF lnH > 0
            * ZAP and fill the actual data
            SQLEXEC(lnH, "SELECT [cDesc], [iBankCode] FROM [Nibis].[dbo].[AC_CbBankRef] ORDER BY [cDesc]", "curBanks")
            SQLDISCONNECT(lnH)
        ENDIF
    ENDPROC

    PROCEDURE Init
        * Bind the RowSources after data is loaded
        This.cmbBank.RowSourceType = 2
        This.cmbBank.RowSource = "curBanks"
        This.cmbBranch.RowSourceType = 2
        This.cmbBranch.RowSource = "curBranches"
        This.cmbBank.ListIndex = 1
    ENDPROC
    
    PROCEDURE cmbBank.InteractiveChange
        LOCAL nBankID, lnH
        nBankID = VAL(TRANSFORM(This.Value))
        
        lnH = SQLSTRINGCONNECT("Driver={SQL Server};Server=SERVER_NAME;Database=DATABASE_NAME;Uid=USERNAME;Pwd=USER_PASSWORD;")
        IF lnH > 0
            SQLEXEC(lnH, "SELECT [cBranchDesc], [iBranchCode] FROM [Nibis].[dbo].[AC_CbBranchRef] WHERE [iBankCode] = ?nBankID ORDER BY [cBranchDesc]", "curBranches")
            SQLDISCONNECT(lnH)
            
            ThisForm.cmbBranch.Enabled = .T.
            ThisForm.cmbBranch.Requery()
            ThisForm.cmbBranch.ListIndex = 1 
        ENDIF
    ENDPROC
    
    PROCEDURE btnSave.Click
        ThisForm.nCode = VAL(TRANSFORM(ThisForm.cmbBank.Value))
        ThisForm.nBranch = VAL(TRANSFORM(ThisForm.cmbBranch.Value))
        ThisForm.cAcc = ALLTRIM(ThisForm.txtAcc.Value)
        
        IF ThisForm.nCode > 0 AND !EMPTY(ThisForm.cAcc)
            ThisForm.lSaved = .T.
            ThisForm.Hide()
        ELSE
            MESSAGEBOX("Please select a bank and enter account number.", 48, "Incomplete")
        ENDIF
    ENDPROC
    
    PROCEDURE btnCancel.Click
        ThisForm.Hide()
    ENDPROC
ENDDEFINE