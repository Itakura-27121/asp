<!-- download_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apblnIsError				'エラー区分
    Dim aplngTani
    Dim aplngTaishoData
    Dim aplngFileType
    Dim aplngHeader
    Dim aplngTenpoInfo
    Dim aplngTenpoInfoItem
    Dim aplngTenpoInfoFormat
    Dim aplngMenuInfo

    Dim apstrTargetDate
    Dim apstrKigyoNm
    Dim apstrGyotaiNm
    Dim apstrTenpoNm

    Dim apstrFileNm

    Dim apstrDisp_Tani
    Dim apstrDisp_TaishoData
    Dim apstrDisp_FileType
    Dim apstrDisp_Header
    Dim apstrDisp_TenpoInfo
    Dim apstrDisp_TenpoInfoItem
    Dim apstrDisp_TenpoInfoFormat
    Dim apstrDisp_Tenpo_Title

    Dim apstrDisp_MenuInfo
    Dim apstrDisp_Sort_Tenpo
    Dim apstrDisp_Sort_MenuBumon
    Dim apstrDisp_Sort_Menu


    Dim apblnTenpoCdDisabledFlg
    Dim apstrSelectGyotaiCd
    Dim apstrSelectTenpoCd

    Dim apstrKitenBi				'基点日


Sub asInitialize_Download()
'************************************************************************
'*	関数名			: Sub asMainLogic_Download
'*	機能概要		: ダウンロード実行画面用の処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴        : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
	Dim xWshShell
    Dim xCommand

	apstrSessionId	= Session.SessionID
	apblnIsError	= False
	
	Call csMonitorLog("download_vbs.asp", "START")

    apstrCreateDate = cfSetDateTime()

    aplngTani = cfTryCLng(Trim(Request("rdoTani")), 1)                      '単位
    aplngTaishoData = cfTryCLng(Trim(Request("rdoTaishoData")), 1)          '対象データ
    If (aplngTaishoData = P_CON_TAISHO_MENUBUMON) Then
        aplngFileType = P_CON_FILETYPE_CSV
    Else
        aplngFileType = cfTryCLng(Trim(Request("rdoFileType")), 0)          'ファイル出力形式
    End If
    
    aplngHeader = cfTryCLng(Trim(Request("rdoHeader")), 9)                  '固定長ﾍｯﾀﾞｰ出力
    aplngTenpoInfo = cfTryCLng(Trim(Request("rdoTenpoInfo")), 9)            '店舗情報
    aplngTenpoInfoItem = cfTryCLng(Trim(Request("rdoTenpoInfoItem")), 9)    '店舗情報出力項目
    aplngTenpoInfoFormat = cfTryCLng(Trim(Request("rdoTenpoInfoFormat")), 9)'店舗情報出力方式
    aplngMenuInfo = cfTryCLng(Trim(Request("rdoMenuInfo")), 9)              '重複ﾒﾆｭｰ情報出力
    apstrGyotaiNm = Trim(Request("hidGyotaiSelect"))
    apstrTenpoNm = Trim(Request("hidTenpoSelect"))
    apstrKigyoNm = Trim(Request("hidKigyoSelect"))
    apintOutputType = cfTryCLng(Trim(Request("hidOutputType")), 0)
    apblnTenpoCdDisabledFlg = Trim(Request("hidTenpoCdFlg"))

    apstrSelectGyotaiCd = Trim(Request("hidSelectedGyotaiCd"))
    apstrKitenBi = Trim(Request("hidKitenDay"))

    if (aplngTani = P_CON_TANI_TENPO) Then
        '対象店舗CDを取得
        If Not(afGetTepoCd()) Then
            apblnIsError = True
            Exit Sub
        End If
    End If


	'検索条件をワークテーブルに登録
	If Not(afInsertWorkCSVData) Then
		apblnIsError = True
		Exit Sub
	End If

    '表示名セット
    Call asSetDispNm()

    err.Clear

	' バッチ処理EXEを実行
	Set xWshShell = Server.CreateObject("WScript.Shell")

	xCommand = right("00000000000000000000" & apstrSessionId,20)	'セッションID
	xCommand = xCommand & apstrCreateDate					'更新日付

	xWshShell.Run SERVER_EXEPATH & "gmf510.exe " & xCommand & ASPIT_TYPE

	Set xWshShell = Nothing

	If err <> 0 Then
		apblnIsError = True
		apstrMessage = MSG_ERR001
		Exit Sub
	End If
	
    apstrPathName = apstrSessionId & Replace(Replace(Replace(apstrCreateDate," ",""),"/",""),":","")
	
    Call csMonitorLog("download_vbs.asp", "END")
		
End Sub

Sub asSetDispNm()
'************************************************************************
'*	関数名			: Sub asSetDispNm
'*	機能概要		: 入力された検索条件のワークテーブル登録処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴        : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************

    '単位
    If (aplngTani = P_CON_TANI_GYOTAI) Then
        apstrDisp_Tani = "業態メニュー"
        apstrDisp_Tenpo_Title = "業態"
    Else
        apstrDisp_Tani = "店舗メニュー"
        apstrDisp_Tenpo_Title = "店舗"
    End If

    '対象データ
    If apintFcMode = G_CON_FC_MODE_NORMAL Then
        If (aplngTaishoData = P_CON_TAISHO_MENU) Then
            apstrDisp_TaishoData = "メニュー"
        Else
            apstrDisp_TaishoData = "メニュー部門"
        End If
    Else
    'ｼﾞｰ
        If (aplngTaishoData = P_CON_TAISHO_MENU) Then
            apstrDisp_TaishoData = "店舗メニュー"
        Else
            apstrDisp_TaishoData = "店舗メニュー部門"
        End If
    End If


    'ファイル出力形式 
    If (aplngFileType = P_CON_FILETYPE_CSV) Then
        apstrDisp_FileType = "CSV"
    Else
        apstrDisp_FileType = "固定長"
    End If


    '固定長ﾍｯﾀﾞｰ出力
    If (aplngHeader = P_CON_HEADER_ARI) Then
        apstrDisp_Header = "出力あり"
    Else
        apstrDisp_Header = "出力なし"
    End If

    '店舗情報
    If (aplngTenpoInfo = P_CON_TENPO_INFO_ARI) Then
        apstrDisp_TenpoInfo = "出力あり"
    Else
        apstrDisp_TenpoInfo = "出力なし"
    End If

    '店舗情報出力項目
    '単位が業態メニューの場合
    If (aplngTani = P_CON_TANI_GYOTAI) Then
        If (aplngTenpoInfoItem = P_CON_TENPO_ITEM_CD) Then
            apstrDisp_TenpoInfoItem = "業態ｺｰﾄﾞ"
        ElseIf (aplngTenpoInfoItem = P_CON_TENPO_ITEM_NM) Then
            apstrDisp_TenpoInfoItem = "業態名"
        Else
            apstrDisp_TenpoInfoItem = "業態ｺｰﾄﾞ/業態名"
        End If
    '単位が店舗メニューの場合
    Else
        If (aplngTenpoInfoItem = P_CON_TENPO_ITEM_CD) Then
            apstrDisp_TenpoInfoItem = "店舗ｺｰﾄﾞ"
        ElseIf (aplngTenpoInfoItem = P_CON_TENPO_ITEM_NM) Then
            apstrDisp_TenpoInfoItem = "店舗名"
        Else
            apstrDisp_TenpoInfoItem = "店舗ｺｰﾄﾞ/店舗名"
        End If
    End If

    '店舗情報出力方式
    If (aplngTenpoInfoFormat = P_CON_TENPO_FORMAT_HEADER) Then
        apstrDisp_TenpoInfoFormat = "ﾍｯﾀﾞｰ出力"
    Else
        apstrDisp_TenpoInfoFormat = "項目追加出力"
    End If

    '重複ﾒﾆｭｰ情報出力
    If (aplngMenuInfo = P_CON_MENU_INFO_ALL) Then
        apstrDisp_MenuInfo = "全て"
    Else
        apstrDisp_MenuInfo = "マージ"
    End If

    If (Request("txtTenpoCd") = "") Then
        apstrDisp_Sort_Tenpo = "指定なし"
    Else
        apstrDisp_Sort_Tenpo = Request("txtTenpoCd")
    End If

    If (Request("txtMenuBumonCd") = "") Then
        apstrDisp_Sort_MenuBumon = "指定なし"
    Else
        apstrDisp_Sort_MenuBumon = Request("txtMenuBumonCd")
    End If
    
    If (Request("txtMenuCd") = "") Then
        apstrDisp_Sort_Menu = "指定なし"
    Else
        apstrDisp_Sort_Menu = Request("txtMenuCd")
    End If

    '対象日
    If (Request("dateTargetDateFrom_Y") = "") Then
        apstrTargetDate = "指定なし"
    Else
        apstrTargetDate = Request("dateTargetDateFrom_Y") & "年" & Request("dateTargetDateFrom_M") & "月" & Request("dateTargetDateFrom_D") & "日"
    End If



End Sub
Function afGetTepoCd()
'************************************************************************
'*	関数名			: Function afGetTepoCd
'*	機能概要		: M_ﾒﾆｭｰﾀﾞｳﾝﾛｰﾄﾞ設定の存在チェック
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴        : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
Dim xTenpoArray
Dim xGyotaiArray
Dim xTenpoCd
Dim xTempCnt
Dim xTempTbl()
Dim xIdx

	afGetTepoCd = False

    Set xParameterList = New ParameterList

    xGyotaiArray    = Split(Request("selGyotai"), ",")
    xTenpoArray     = Split(Request("selTenpo"), ",")

	xSql = ""
	xSql = xSql & " SELECT M_店舗.店舗CD "	
	xSql = xSql & " FROM M_店舗 "	
    xSql = xSql & " INNER JOIN ("			
    xSql = xSql &   cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, Request("hidKitenDay"), Request("selKigyo"), "0",xParameterList)			
    xSql = xSql & " ) WK_選択店舗 "			
    xSql = xSql & " ON  M_店舗.企業CD = WK_選択店舗.企業CD"			
    xSql = xSql & "	AND	M_店舗.店舗CD = WK_選択店舗.店舗CD "	
    xSql = xSql & "	Where M_店舗.店舗区分 = 0 "	

	'業態・店舗選択時
	If (Request("selGyotai") <> "" And  Request("selTenpo") <> "") Then
	    xSql = xSql & " AND (M_店舗.業態CD IN ( "
        For xIdx = 0 To Ubound(xGyotaiArray)
            If xIdx <> 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
		    Call xParameterList.AddNumeric(xGyotaiArray(xIdx), 4, 0)	    '業態CD:Numeric(4, 0)
        Next 
	    xSql = xSql & " ) "

	    xSql = xSql & " Or WK_選択店舗.表示順 IN ( "
        For xIdx = 0 To Ubound(xTenpoArray)
            If xIdx <> 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
		    Call xParameterList.AddNumeric(xTenpoArray(xIdx), 4, 0)	        '店舗CD:Numeric(4, 0)
        Next 
	    xSql = xSql & " )) "
		    
	Else
		'業態選択時
        If (Request("selGyotai") <> "") Then
	        xSql = xSql & " AND M_店舗.業態CD IN ( "
            For xIdx = 0 To Ubound(xGyotaiArray)
                If xIdx <> 0 Then
                    xSql = xSql & ","
                End If
                xSql = xSql & "?"
		        Call xParameterList.AddNumeric(xGyotaiArray(xIdx), 4, 0)	'業態CD:Numeric(4, 0)
            Next 
	        xSql = xSql & " ) "
        End If

		'店舗選択時
		if (Request("selTenpo") <> "") Then
	        xSql = xSql & " AND WK_選択店舗.表示順 IN ( "
            For xIdx = 0 To Ubound(xTenpoArray)
                If xIdx <> 0 Then
                    xSql = xSql & ","
                End If
                xSql = xSql & "?"
		        Call xParameterList.AddNumeric(xTenpoArray(xIdx), 4, 0)	    '店舗CD:Numeric(4, 0)
            Next 
	        xSql = xSql & " ) "

		End If
	End If

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTepoCd(download_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        'ファイル出力形式が固定長の場合、複数店舗不可
        If aplngFileType = P_CON_FILETYPE_KOTEI And xTempCnt > 1 Then
            apstrMessage = P_CON_ERR_TENPO_MULTISELECT
            Exit Function
        End If

        For xIdx = 0 To Ubound(xTempTbl,2)
            If (xIdx  = 0) then
                apstrSelectTenpoCd = xTempTbl(0,xIdx)
            Else
                apstrSelectTenpoCd = apstrSelectTenpoCd & "," & xTempTbl(0,xIdx)
            End If
        Next

    Case SQL_DATA_NONE
		apstrMessage = P_CON_MSG_SHORI_TAISHO_NASHI
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apstrMessage = MSG_ERR001
        Else
			apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select


	Set xParameterList = Nothing
	    
    afGetTepoCd = True
    
End Function

Function afInsertWorkCSVData()
'************************************************************************
'*  関数名      : Function afInsertWorkCSVData
'*  機能概要    : 入力された検索条件のワークテーブル登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'*              : Rev 19.9.20 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*              : Rev 22.1.6   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 24.4.1   V2A9-492 メニューマスタＵＬ対応項目の追加（s-1279） by 山下
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRecCnt
Dim xResultCode
Dim xOutputType
Dim xDLKoumoku
Dim xDLPlusKoumoku
Dim xDLPlusKoumokuNm
Dim xSqlItem

Dim xKeyNm
Dim xTenpoKeyNo
Dim xTsuikaKomoku

    	    	
	afInsertWorkCSVData = False

    xSqlItem = ""


    If (aplngTani = P_CON_TANI_GYOTAI) Then
        '-----------------------------------------------
        '             業態情報出力項目
        '-----------------------------------------------
        Select Case aplngTenpoInfoItem
        Case P_CON_TENPO_ITEM_CD '業態ｺｰﾄﾞ
		    xTsuikaKomoku = ",TBL_ﾒｲﾝ.業態CD"
            xDLPlusKoumokuNm = ",業態CD"
		    xTenpoKeyNo=12
        Case P_CON_TENPO_ITEM_NM '業態名
 		    xTsuikaKomoku = ",M_業態.業態名称"
            xDLPlusKoumokuNm = ",業態名称"
		    xTenpoKeyNo=12
        Case P_CON_TENPO_ITEM_CDNM '業態ｺｰﾄﾞ/業態名
		    xTsuikaKomoku = ",TBL_ﾒｲﾝ.業態CD,M_業態.業態名称"
            xDLPlusKoumokuNm = ",業態CD,業態名称"
		    xTenpoKeyNo=13
        Case Else
		    xTsuikaKomoku = ""
		    xTenpoKeyNo=11
        End Select

    Else

        '-----------------------------------------------
        '             店舗情報出力項目
        '-----------------------------------------------
        Select Case aplngTenpoInfoItem
        Case P_CON_TENPO_ITEM_CD '店舗ｺｰﾄﾞ

		    xTsuikaKomoku = ",TBL_ﾒｲﾝ.店舗CD"
            xDLPlusKoumokuNm = ",店舗CD"
		    xTenpoKeyNo=12
        Case P_CON_TENPO_ITEM_NM '店舗名

 		    xTsuikaKomoku = ",M_店舗.店舗名称"
            xDLPlusKoumokuNm = ",店舗名称"
		    xTenpoKeyNo=12
        Case P_CON_TENPO_ITEM_CDNM '店舗ｺｰﾄﾞ/店舗名

		    xTsuikaKomoku = ",TBL_ﾒｲﾝ.店舗CD,M_店舗.店舗名称"
            xDLPlusKoumokuNm = ",店舗CD,店舗名称"
		    xTenpoKeyNo=13
        Case Else'非活性
		    xTsuikaKomoku = ""
		    xTenpoKeyNo=11
        End Select
    End If  

    '店舗情報出力方式
    If (aplngTenpoInfoFormat = P_CON_TENPO_FORMAT_ITEM) Then
    '項目追加出力
		xDLPlusKoumoku = xTsuikaKomoku
		xTsuikaKomoku = ""
    Else
    'ﾍｯﾀﾞｰ出力
		xDLPlusKoumokuNm = ""
   End If

    '重複ﾒﾆｭｰ情報出力
    If (aplngMenuInfo = P_CON_MENU_INFO_MERGE) Then
    'マージ
		xKeyNm=",1 架空CD"
    Else
    '全て
        If (aplngTani = P_CON_TANI_GYOTAI) Then
            xKeyNm=",TBL_ﾒｲﾝ.業態CD"
        Else
            xKeyNm=",TBL_ﾒｲﾝ.店舗CD"
        End If
    End If


    '対象データ
    If (aplngTaishoData = P_CON_TAISHO_MENU) Then
    'メニュー
    '**********************************************
    '           対象データ：メニュー
    '**********************************************

        xSqlItem = "SELECT DISTINCT 予約日,ﾒﾆｭｰ部門CD"

        If (aplngFileType = P_CON_FILETYPE_KOTEI) Then
        '固定長
			xSqlItem = xSqlItem & ",right('00000000' + TBL_ﾒｲﾝ.ﾒﾆｭｰCD,8) as ﾒﾆｭｰCD"
		Else
        'CSV
			xSqlItem = xSqlItem & ",TBL_ﾒｲﾝ.ﾒﾆｭｰCD"
		End If


        '単位
        If (aplngTani = P_CON_TANI_GYOTAI) Then
        '**-------------------------------------------**
        '                   業態
        '**-------------------------------------------**
            apstrFileNm = "menu"

            xDLKoumoku="予約日,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売価,原価,原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分,消費税率区分" & xDLPlusKoumokuNm & ",分類設定区分,ﾒﾆｭｰ分類1,ﾒﾆｭｰ分類2" 
 		    
            xSqlItem = xSqlItem & ",ﾒﾆｭｰ名称,売価" 
            xSqlItem = xSqlItem & ",CASE ﾒﾆｭｰ原価小数入力ﾌﾗｸﾞ WHEN 0 THEN CAST(FLOOR(原価) as float) WHEN 1 THEN 原価 END AS 原価" 
            xSqlItem = xSqlItem & ",原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分,消費税率区分" 
            xSqlItem = xSqlItem & xDLPlusKoumoku & xKeyNm & xTsuikaKomoku 
            xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL THEN M_ﾒﾆｭｰ分類選択.Key区分 ELSE ISNULL(M_ﾒﾆｭｰ分類選択.Key区分, 0) END AS 分類設定区分"
            xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL"
            xSqlItem = xSqlItem & " THEN (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 2 AND KeyCD = M_業態.業態CD)"
            xSqlItem = xSqlItem & " ELSE (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 0 AND KeyCD = M_業態.業態CD)"
            xSqlItem = xSqlItem & " END AS ﾒﾆｭｰ分類1"
            xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL"
            xSqlItem = xSqlItem & " THEN (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2 AND Key区分 = 2 AND KeyCD = M_業態.業態CD)"
            xSqlItem = xSqlItem & " ELSE (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2 AND Key区分 = 0 AND KeyCD = M_業態.業態CD)"
            xSqlItem = xSqlItem & " END AS ﾒﾆｭｰ分類2"
            xSqlItem = xSqlItem & " FROM M_ﾒﾆｭｰ TBL_ﾒｲﾝ"

		    '店舗名、店舗ｺｰﾄﾞ/店舗名
            xSqlItem = xSqlItem & " LEFT JOIN M_業態"
            xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_業態.企業CD"
            xSqlItem = xSqlItem &  " AND TBL_ﾒｲﾝ.業態CD=M_業態.業態CD"

            '分類設定区分、ﾒﾆｭｰ分類1、ﾒﾆｭｰ分類2
            xSqlItem = xSqlItem & " LEFT JOIN M_ﾒﾆｭｰ分類選択"
            xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_ﾒﾆｭｰ分類選択.企業CD"
            xSqlItem = xSqlItem &  " AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD=M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
            xSqlItem = xSqlItem &  " AND M_ﾒﾆｭｰ分類選択.Key区分 = 2"
            xSqlItem = xSqlItem &  " AND M_ﾒﾆｭｰ分類選択.KeyCD = M_業態.業態CD"
            xSqlItem = xSqlItem &  " AND NOT EXISTS ("
            xSqlItem = xSqlItem &  "    SELECT * FROM M_ﾒﾆｭｰ分類選択"
            xSqlItem = xSqlItem &  "    WHERE TBL_ﾒｲﾝ.企業CD=M_ﾒﾆｭｰ分類選択.企業CD"
            xSqlItem = xSqlItem &  "    AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD=M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
            xSqlItem = xSqlItem &  "    AND M_ﾒﾆｭｰ分類選択.Key区分 = 0"
            xSqlItem = xSqlItem &  "    AND M_ﾒﾆｭｰ分類選択.KeyCD = M_業態.業態CD"
            xSqlItem = xSqlItem &  "    )"

            'ﾒﾆｭｰ原価小数入力ﾌﾗｸﾞによる原価の桁数(0:整数6桁、1:整数6桁、小数2桁)
            xSqlItem = xSqlItem & " INNER JOIN M_企業修正"
            xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_企業修正.企業CD"
            
		    xSqlItem = xSqlItem & " WHERE TBL_ﾒｲﾝ.企業CD = " & Request("selKigyo")
		    xSqlItem = xSqlItem & " AND TBL_ﾒｲﾝ.業態CD IN (" & apstrSelectGyotaiCd & ")"   

        Else
        '**-------------------------------------------**
        '                   店舗
        '**-------------------------------------------**
            apstrFileNm = "tenpomenu"
            xDLKoumoku="予約日,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売価,原価,原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分,消費税率区分,分類設定区分,ﾒﾆｭｰ分類1,ﾒﾆｭｰ分類2" & xDLPlusKoumokuNm

 		    xSqlItem = xSqlItem & ",ﾒﾆｭｰ名称,売価" 
 		    If (aplngFileType = P_CON_FILETYPE_KOTEI) Then
 		        xSqlItem = xSqlItem & ",原価" 
 		    Else
 		        xSqlItem = xSqlItem & ",CASE ﾒﾆｭｰ原価小数入力ﾌﾗｸﾞ WHEN 0 THEN CAST(FLOOR(原価) as float) WHEN 1 THEN 原価 END AS 原価" 
 		    End If
 		    xSqlItem = xSqlItem & ",原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分,消費税率区分" 
 		    xSqlItem = xSqlItem & xDLPlusKoumoku & xKeyNm & xTsuikaKomoku
 		    If (aplngFileType <> P_CON_FILETYPE_KOTEI) Then
 		        'CSV出力
 		        xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL THEN M_ﾒﾆｭｰ分類選択.Key区分 ELSE ISNULL(M_ﾒﾆｭｰ分類選択.Key区分, 1) END AS 分類設定区分"
 		        xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL"
 		        xSqlItem = xSqlItem & " THEN (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 2 AND KeyCD = M_店舗.業態CD)"
 		        xSqlItem = xSqlItem & " ELSE (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 1 AND KeyCD = M_店舗.店舗CD)"
 		        xSqlItem = xSqlItem & " END AS ﾒﾆｭｰ分類1"
 		        xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL"
 		        xSqlItem = xSqlItem & " THEN (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2 AND Key区分 = 2 AND KeyCD = M_店舗.業態CD)"
 		        xSqlItem = xSqlItem & " ELSE (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2 AND Key区分 = 1 AND KeyCD = M_店舗.店舗CD)"
 		        xSqlItem = xSqlItem & " END AS ﾒﾆｭｰ分類2"
 		    End If
 		    xSqlItem = xSqlItem & " FROM M_店舗ﾒﾆｭｰ TBL_ﾒｲﾝ"

		    '店舗名、店舗ｺｰﾄﾞ/店舗名
 		    xSqlItem = xSqlItem & " LEFT JOIN M_店舗"
 		    xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_店舗.企業CD"
 		    xSqlItem = xSqlItem &  " AND TBL_ﾒｲﾝ.店舗CD=M_店舗.店舗CD"

 		    If (aplngFileType <> P_CON_FILETYPE_KOTEI) Then
 		        'CSV出力
 		        '分類設定区分、ﾒﾆｭｰ分類1、ﾒﾆｭｰ分類2
 		        xSqlItem = xSqlItem & " LEFT JOIN M_ﾒﾆｭｰ分類選択"
 		        xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_ﾒﾆｭｰ分類選択.企業CD"
 		        xSqlItem = xSqlItem &  " AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD=M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
 		        xSqlItem = xSqlItem &  " AND M_ﾒﾆｭｰ分類選択.Key区分 = 2"
 		        xSqlItem = xSqlItem &  " AND M_ﾒﾆｭｰ分類選択.KeyCD = M_店舗.業態CD"
 		        xSqlItem = xSqlItem &  " AND NOT EXISTS ("
 		        xSqlItem = xSqlItem &  "    SELECT * FROM M_ﾒﾆｭｰ分類選択"
 		        xSqlItem = xSqlItem &  "    WHERE TBL_ﾒｲﾝ.企業CD=M_ﾒﾆｭｰ分類選択.企業CD"
 		        xSqlItem = xSqlItem &  "    AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD=M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
 		        xSqlItem = xSqlItem &  "    AND M_ﾒﾆｭｰ分類選択.Key区分 = 1"
 		        xSqlItem = xSqlItem &  "    AND M_ﾒﾆｭｰ分類選択.KeyCD = M_店舗.店舗CD"
 		        xSqlItem = xSqlItem &  "    )"
 		        'ﾒﾆｭｰ原価小数入力ﾌﾗｸﾞによる原価の桁数(0:整数6桁、1:整数6桁、小数2桁)
 		        xSqlItem = xSqlItem & " INNER JOIN M_企業修正"
 		        xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_企業修正.企業CD"
 		    End If
            
		    xSqlItem = xSqlItem & " WHERE TBL_ﾒｲﾝ.企業CD = " & Request("selKigyo")
		    xSqlItem = xSqlItem & " AND TBL_ﾒｲﾝ.店舗CD IN (" & apstrSelectTenpoCd & ")"   

        End If
        
        If Request("dateTargetDateFrom_Y") <> "" then
			xSqlItem = xSqlItem & " AND 予約日 <= '" & Request("dateTargetDateFrom_Y") & "/" & Request("dateTargetDateFrom_M") & "/" & Request("dateTargetDateFrom_D") & "'"
			xSqlItem = xSqlItem & " AND 新予約日 > '" & Request("dateTargetDateFrom_Y") & "/" & Request("dateTargetDateFrom_M") & "/" & Request("dateTargetDateFrom_D") & "'"
			xSqlItem = xSqlItem & " AND 終了日 >= '" & Request("dateTargetDateFrom_Y") & "/" & Request("dateTargetDateFrom_M") & "/" & Request("dateTargetDateFrom_D") & "'"

        ElseIf (aplngFileType = P_CON_FILETYPE_KOTEI) Then
        '固定長
			xSqlItem = xSqlItem & " AND 予約日 <= '" & Format(now,"yyyy/mm/dd") & "'"
			xSqlItem = xSqlItem & " AND 新予約日 > '" & Format(now,"yyyy/mm/dd") & "'"
			xSqlItem = xSqlItem & " AND 終了日 >= '" & Format(now,"yyyy/mm/dd") & "'"
        End If

        If (aplngFileType = P_CON_FILETYPE_KOTEI) Then
        '固定長
			xSqlItem = xSqlItem & " AND DATALENGTH(TBL_ﾒｲﾝ.ﾒﾆｭｰCD) <= 4"
			xSqlItem = xSqlItem & " AND isnumeric(TBL_ﾒｲﾝ.ﾒﾆｭｰCD) = 1"
			xSqlItem = xSqlItem & " AND right('0000' + TBL_ﾒｲﾝ.ﾒﾆｭｰCD,4) >='0001'"
			xSqlItem = xSqlItem & " AND right('0000' + TBL_ﾒｲﾝ.ﾒﾆｭｰCD,4) <='3072'"
        End If

        '重複ﾒﾆｭｰ情報出力
        If (aplngMenuInfo = P_CON_MENU_INFO_ALL) Then
        '全て
			xSqlItem = xSqlItem & " UNION ALL"
        Else
        'マージ
			xSqlItem = xSqlItem & " UNION"
        End If

		xSqlItem = xSqlItem & " SELECT DISTINCT 新予約日,新ﾒﾆｭｰ部門CD"

        If (aplngFileType = P_CON_FILETYPE_KOTEI) Then
        '固定長
			xSqlItem = xSqlItem & ",right('00000000' + TBL_ﾒｲﾝ.ﾒﾆｭｰCD,8) as ﾒﾆｭｰCD"
		Else
        'CSV
			xSqlItem = xSqlItem & ",TBL_ﾒｲﾝ.ﾒﾆｭｰCD"
		End If

        If (aplngTani = P_CON_TANI_GYOTAI) Then
        '**-------------------------------------------**
        '                   業態
        '**-------------------------------------------**
		    xSqlItem = xSqlItem & ",新ﾒﾆｭｰ名称,新売価"
 		    xSqlItem = xSqlItem & ",CASE ﾒﾆｭｰ原価小数入力ﾌﾗｸﾞ WHEN 0 THEN CAST(FLOOR(新原価) as float) WHEN 1 THEN 新原価 END AS 新原価" 
 		    xSqlItem = xSqlItem & ",新原価率,新発注ﾘｰﾄﾞﾀｲﾑ,新消費税区分,新消費税率区分" 
		    xSqlItem = xSqlItem & xDLPlusKoumoku &xKeyNm & xTsuikaKomoku
		    xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL THEN M_ﾒﾆｭｰ分類選択.Key区分 ELSE ISNULL(M_ﾒﾆｭｰ分類選択.Key区分, 0) END AS 分類設定区分"
		    xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL"
		    xSqlItem = xSqlItem & " THEN (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 2 AND KeyCD = M_業態.業態CD)"
		    xSqlItem = xSqlItem & " ELSE (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 0 AND KeyCD = M_業態.業態CD)"
		    xSqlItem = xSqlItem & " END AS ﾒﾆｭｰ分類1"
		    xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL"
		    xSqlItem = xSqlItem & " THEN (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2 AND Key区分 = 2 AND KeyCD = M_業態.業態CD)"
		    xSqlItem = xSqlItem & " ELSE (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2 AND Key区分 = 0 AND KeyCD = M_業態.業態CD)"
		    xSqlItem = xSqlItem & " END AS ﾒﾆｭｰ分類2"
		    xSqlItem = xSqlItem & " FROM M_ﾒﾆｭｰ TBL_ﾒｲﾝ"
       

            '店舗名、店舗ｺｰﾄﾞ/店舗名
		    xSqlItem = xSqlItem & " LEFT JOIN M_業態"
		    xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_業態.企業CD"
		    xSqlItem = xSqlItem &  " AND TBL_ﾒｲﾝ.業態CD=M_業態.業態CD"

            '分類設定区分、ﾒﾆｭｰ分類1、ﾒﾆｭｰ分類2
		    xSqlItem = xSqlItem & " LEFT JOIN M_ﾒﾆｭｰ分類選択"
		    xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_ﾒﾆｭｰ分類選択.企業CD"
		    xSqlItem = xSqlItem &  " AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD=M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
		    xSqlItem = xSqlItem &  " AND M_ﾒﾆｭｰ分類選択.Key区分 = 2"
		    xSqlItem = xSqlItem &  " AND M_ﾒﾆｭｰ分類選択.KeyCD = M_業態.業態CD"
		    xSqlItem = xSqlItem &  " AND NOT EXISTS ("
		    xSqlItem = xSqlItem &  "    SELECT * FROM M_ﾒﾆｭｰ分類選択"
		    xSqlItem = xSqlItem &  "    WHERE TBL_ﾒｲﾝ.企業CD=M_ﾒﾆｭｰ分類選択.企業CD"
		    xSqlItem = xSqlItem &  "    AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD=M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
		    xSqlItem = xSqlItem &  "    AND M_ﾒﾆｭｰ分類選択.Key区分 = 0"
		    xSqlItem = xSqlItem &  "    AND M_ﾒﾆｭｰ分類選択.KeyCD = M_業態.業態CD"
		    xSqlItem = xSqlItem &  "    )"

		    'ﾒﾆｭｰ原価小数入力ﾌﾗｸﾞによる原価の桁数(0:整数6桁、1:整数6桁、小数2桁)
		    xSqlItem = xSqlItem & " INNER JOIN M_企業修正"
		    xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_企業修正.企業CD"

		    xSqlItem = xSqlItem & " WHERE TBL_ﾒｲﾝ.企業CD = " & Request("selKigyo")
		    xSqlItem = xSqlItem & " AND TBL_ﾒｲﾝ.業態CD IN (" & apstrSelectGyotaiCd & ")"      
    
        Else
        '**-------------------------------------------**
        '                   店舗
        '**-------------------------------------------**
		    xSqlItem = xSqlItem & ",新ﾒﾆｭｰ名称,新売価"
 		    If (aplngFileType = P_CON_FILETYPE_KOTEI) Then
 		        xSqlItem = xSqlItem & ",新原価" 
 		    Else
 		        xSqlItem = xSqlItem & ",CASE ﾒﾆｭｰ原価小数入力ﾌﾗｸﾞ WHEN 0 THEN CAST(FLOOR(新原価) as float) WHEN 1 THEN 新原価 END AS 新原価" 
 		    End If
 		    xSqlItem = xSqlItem & ",新原価率,新発注ﾘｰﾄﾞﾀｲﾑ,新消費税区分,新消費税率区分" 
		    xSqlItem = xSqlItem & xDLPlusKoumoku & xKeyNm & xTsuikaKomoku
 		    If (aplngFileType <> P_CON_FILETYPE_KOTEI) Then
 		        'CSV出力
		        xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL THEN M_ﾒﾆｭｰ分類選択.Key区分 ELSE ISNULL(M_ﾒﾆｭｰ分類選択.Key区分, 1) END AS 分類設定区分"
		        xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL"
		        xSqlItem = xSqlItem & " THEN (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 2 AND KeyCD = M_店舗.業態CD)"
		        xSqlItem = xSqlItem & " ELSE (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 1 AND KeyCD = M_店舗.店舗CD)"
		        xSqlItem = xSqlItem & " END AS ﾒﾆｭｰ分類1"
		        xSqlItem = xSqlItem & ",CASE WHEN M_ﾒﾆｭｰ分類選択.企業CD IS NOT NULL"
		        xSqlItem = xSqlItem & " THEN (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2 AND Key区分 = 2 AND KeyCD = M_店舗.業態CD)"
		        xSqlItem = xSqlItem & " ELSE (SELECT STRING_AGG(ﾒﾆｭｰ分類CD, ';') FROM M_ﾒﾆｭｰ分類選択 WHERE TBL_ﾒｲﾝ.企業CD = M_ﾒﾆｭｰ分類選択.企業CD AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD = M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類区分 = 2 AND Key区分 = 1 AND KeyCD = M_店舗.店舗CD)"
		        xSqlItem = xSqlItem & " END AS ﾒﾆｭｰ分類2"
		    End If
		    xSqlItem = xSqlItem & " FROM M_店舗ﾒﾆｭｰ TBL_ﾒｲﾝ"
        
            '店舗名、店舗ｺｰﾄﾞ/店舗名
		    xSqlItem = xSqlItem & " LEFT JOIN M_店舗"
		    xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_店舗.企業CD"
		    xSqlItem = xSqlItem &  " AND TBL_ﾒｲﾝ.店舗CD=M_店舗.店舗CD"
		    If (aplngFileType <> P_CON_FILETYPE_KOTEI) Then
 		        'CSV出力
		        '分類設定区分、ﾒﾆｭｰ分類1、ﾒﾆｭｰ分類2
		        xSqlItem = xSqlItem & " LEFT JOIN M_ﾒﾆｭｰ分類選択"
		        xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_ﾒﾆｭｰ分類選択.企業CD"
		        xSqlItem = xSqlItem &  " AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD=M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
		        xSqlItem = xSqlItem &  " AND M_ﾒﾆｭｰ分類選択.Key区分 = 2"
		        xSqlItem = xSqlItem &  " AND M_ﾒﾆｭｰ分類選択.KeyCD = M_店舗.業態CD"
		        xSqlItem = xSqlItem &  " AND NOT EXISTS ("
		        xSqlItem = xSqlItem &  "    SELECT * FROM M_ﾒﾆｭｰ分類選択"
		        xSqlItem = xSqlItem &  "    WHERE TBL_ﾒｲﾝ.企業CD=M_ﾒﾆｭｰ分類選択.企業CD"
		        xSqlItem = xSqlItem &  "    AND TBL_ﾒｲﾝ.ﾒﾆｭｰCD=M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰCD"
		        xSqlItem = xSqlItem &  "    AND M_ﾒﾆｭｰ分類選択.Key区分 = 1"
		        xSqlItem = xSqlItem &  "    AND M_ﾒﾆｭｰ分類選択.KeyCD = M_店舗.店舗CD"
		        xSqlItem = xSqlItem &  "    )"
 		        'ﾒﾆｭｰ原価小数入力ﾌﾗｸﾞによる原価の桁数(0:整数6桁、1:整数6桁、小数2桁)
 		        xSqlItem = xSqlItem & " INNER JOIN M_企業修正"
 		        xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_企業修正.企業CD"
		    End If

		    xSqlItem = xSqlItem & " WHERE TBL_ﾒｲﾝ.企業CD = " & Request("selKigyo")
		    xSqlItem = xSqlItem & " AND TBL_ﾒｲﾝ.店舗CD IN (" & apstrSelectTenpoCd & ")"    
    
        End If

		xSqlItem = xSqlItem & " AND 新予約日 <> '9999/99/99'"
		
        If Request("dateTargetDateFrom_Y") <> "" Then
			xSqlItem = xSqlItem & " AND 新予約日 <= '" & Request("dateTargetDateFrom_Y") & "/" & Request("dateTargetDateFrom_M") & "/" & Request("dateTargetDateFrom_D") & "'"
			xSqlItem = xSqlItem & " AND 終了日 > ='" & Request("dateTargetDateFrom_Y") & "/" & Request("dateTargetDateFrom_M") & "/" & Request("dateTargetDateFrom_D") & "'"

        ElseIf (aplngFileType = P_CON_FILETYPE_KOTEI) Then
        '固定長
			xSqlItem = xSqlItem & " AND 新予約日 <= '" & Format(now,"yyyy/mm/dd") & "'"
			xSqlItem = xSqlItem & " AND 終了日 >= '" & Format(now,"yyyy/mm/dd") & "'"
        End If

        If (aplngFileType = P_CON_FILETYPE_KOTEI) Then
        '固定長
			xSqlItem = xSqlItem & " AND DATALENGTH(TBL_ﾒｲﾝ.ﾒﾆｭｰCD) <= 4"
			xSqlItem = xSqlItem & " AND isnumeric(TBL_ﾒｲﾝ.ﾒﾆｭｰCD) = 1"
			xSqlItem = xSqlItem & " AND right('0000' + TBL_ﾒｲﾝ.ﾒﾆｭｰCD,4) >='0001'"
			xSqlItem = xSqlItem & " AND right('0000' + TBL_ﾒｲﾝ.ﾒﾆｭｰCD,4) <='3072'"
        End If

		xSqlItem = xSqlItem & " ORDER BY"

		If Request("txtTenpoCd")>Request("txtMenuBumonCd") Then
			If Request("txtMenuBumonCd")>Request("txtMenuCd") Then
				xSqlItem = xSqlItem & " 3,2," & xTenpoKeyNo
			ElseIf Request("txtTenpoCd")>Request("txtMenuCd") Then
				xSqlItem = xSqlItem & " 2,3," & xTenpoKeyNo
			Else
				xSqlItem = xSqlItem & " 2," & xTenpoKeyNo & ",3"
			End If
		Else
			If Request("txtMenuBumonCd")<Request("txtMenuCd") Then
				xSqlItem = xSqlItem & " " & xTenpoKeyNo & ",2,3"
			ElseIf Request("txtTenpoCd")>Request("txtMenuCd") Then
				xSqlItem = xSqlItem & " 3," & xTenpoKeyNo & ",2"
			Else
				xSqlItem = xSqlItem & " " & xTenpoKeyNo & ",3,2"
			End If
		End If
		xSqlItem = xSqlItem & ",1"


    Else
    '**********************************************
    '           対象データ：メニュー部門
    '**********************************************

        '単位
        If (aplngTani = P_CON_TANI_GYOTAI) Then
        '＜業態メニュー＞
        '**-------------------------------------------**
        '               業態メニュー
        '**-------------------------------------------**
            apstrFileNm = "menubumon"
    		xDLKoumoku="ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD" & xDLPlusKoumokuNm
		    xSqlItem = "SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD" & xDLPlusKoumoku & xKeyNm & xTsuikaKomoku & " FROM M_ﾒﾆｭｰ部門 TBL_ﾒｲﾝ"

            If (aplngTenpoInfoItem <> P_CON_TENPO_ITEM_CD) Then
            '店舗名、店舗ｺｰﾄﾞ/店舗名
			    xSqlItem = xSqlItem & " LEFT JOIN M_業態"
			    xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_業態.企業CD"
			    xSqlItem = xSqlItem &  " AND TBL_ﾒｲﾝ.業態CD=M_業態.業態CD"
		    End If
		    xSqlItem = xSqlItem & " WHERE TBL_ﾒｲﾝ.企業CD=" & Request("selKigyo")
		    xSqlItem = xSqlItem & " AND TBL_ﾒｲﾝ.業態CD IN (" & apstrSelectGyotaiCd & ")"

        Else
        '＜店舗メニュー＞
        '**-------------------------------------------**
        '               店舗メニュー
        '**-------------------------------------------**
            apstrFileNm = "tenpomenubumon"
    		xDLKoumoku="ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD" & xDLPlusKoumokuNm
		    xSqlItem = "SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD" & xDLPlusKoumoku & xKeyNm & xTsuikaKomoku & " FROM M_店舗ﾒﾆｭｰ部門 TBL_ﾒｲﾝ"

            If (aplngTenpoInfoItem <> P_CON_TENPO_ITEM_CD) Then
            '店舗名、店舗ｺｰﾄﾞ/店舗名
			    xSqlItem = xSqlItem & " LEFT JOIN M_店舗"
			    xSqlItem = xSqlItem &   " ON TBL_ﾒｲﾝ.企業CD=M_店舗.企業CD"
			    xSqlItem = xSqlItem &  " AND TBL_ﾒｲﾝ.店舗CD=M_店舗.店舗CD"
		    End If
		    xSqlItem = xSqlItem & " WHERE TBL_ﾒｲﾝ.企業CD=" & Request("selKigyo")
		    xSqlItem = xSqlItem & " AND TBL_ﾒｲﾝ.店舗CD IN (" & apstrSelectTenpoCd & ")"

        End If
		    
        If Request("rdoMenuInfo")="1" Then
        'マージ
			xSqlItem = xSqlItem & " GROUP BY " & xDLKoumoku 
		End If

		xSqlItem = xSqlItem & " ORDER BY"

		If Request("txtTenpoCd") > Request("txtMenuBumonCd") Then
			xSqlItem = xSqlItem & " 1,4"
		Else
			xSqlItem = xSqlItem & " 4,1"
		End If

    End If

    xSqlItem = replace(xSqlItem,"'","$")

    '固定長時、ﾍｯﾀﾞｰの表示・非表示制御
    If Cstr(Request("rdoFileType")) = "1" Then
    '固定長
        If aplngHeader = P_CON_HEADER_NASHI Then

        '出力なし
			'非表示の場合、選択項目を空文字に
			xDLKoumoku = ""

        Else
        '出力あり
			'表示の場合
            If (aplngTani = P_CON_TANI_GYOTAI) Then
            '業態
			    xDLKoumoku = "企業CD,業態CD,予約日,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売価,原価,原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分,消費税率区分,分類設定区分,ﾒﾆｭｰ分類1,ﾒﾆｭｰ分類2,備考"
            Else
            '店舗
			    xDLKoumoku = "企業CD,店舗CD,予約日,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,売価,原価,原価率,発注ﾘｰﾄﾞﾀｲﾑ,消費税区分,消費税率区分,分類設定区分,ﾒﾆｭｰ分類1,ﾒﾆｭｰ分類2,備考"
            End If
        End If
    End If

    If Cstr(Request("rdoFileType")) <> "" Then
        xOutputType = aplngFileType
    Else
        xOutputType = 0
    End If

    Set xParameterList = New ParameterList
    	

	'WM_CSVﾀﾞｳﾝﾛｰﾄﾞ登録処理
	xSql = ""
	xSql = xSql & " INSERT INTO [WM_CSVﾀﾞｳﾝﾛｰﾄﾞ] ("	
	xSql = xSql & " [SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[SQL文]"
	xSql = xSql & ",[処理ﾌﾗｸﾞ]"
	xSql = xSql & ",[ﾃｰﾌﾞﾙ名称]"
	xSql = xSql & ",[選択項目]"
	xSql = xSql & ",[ﾍｯﾀﾞ出力区分]"
	xSql = xSql & ",[ﾌｧｲﾙ出力形式]"
	xSql = xSql & ") VALUES "

	xSql = xSql & "( "
	xSql = xSql & " ?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",0"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",1"
	xSql = xSql & ",?"
	xSql = xSql & ") "

    Call xParameterList.AddVarchar(Session.SessionID, 50)   'SESSIONID
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '作成日時
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
    Call xParameterList.AddVarchar(xSqlItem, 5400)          'SQL文
    Call xParameterList.AddVarchar(apstrFileNm, 50)         'ﾃｰﾌﾞﾙ名称
    Call xParameterList.AddVarchar(xDLKoumoku, 2500)        '選択項目
	Call xParameterList.AddNumeric(xOutputType, 1, 0)       'ﾌｧｲﾙ出力形式

	
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afInsertWorkCSVData(download_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)
   Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select

    Set xParameterList = Nothing

	afInsertWorkCSVData = True
	
End Function



%>