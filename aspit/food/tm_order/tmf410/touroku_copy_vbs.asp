<!-- touroku_copy_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'--前画面引継値
	Dim apintTourokuMode            '登録処理モード（新規 or 更新）
	Dim apstrWkCreateTime           'ワークテーブル作成日時
	Dim apintHacchuBunruiTanni      '発注分類設定単位
	Dim apintColumnCD               '項目CD(業態CD or 店舗CD)
	Dim apstrColumnNM               '項目名称(業態名称 or 店舗名称)
	Dim apintHacchuBunruiCD         '発注分類CD
	Dim apstrHacchuBunruiNM         '発注分類名称
	Dim apstrUseStartDay            '使用開始日
	Dim apstrUseEndDay              '使用終了日
	Dim apintShiyouGyomuKbn         '使用業務区分
	Dim apOBMaintenance_ShiireFlg   'OBメンテナンス権限設定・仕入先
	Dim apOBMaintenance_TenpoFlg    'OBメンテナンス権限設定・店舗
	Dim apHBDispFlg_Shiiresaki      '発注分類選択・仕入先 表示ﾌﾗｸﾞ
	'Rev 14/6/6
	Dim apintHBDispFlg_Shiiresaki
	Dim apintHBDispFlg_Bumon
	Dim apExist_SiireFlg
	Dim apExist_BumonFlg
	
	'--複写処理用
	Dim apOB_Shiire_CopyFlg         'OBメンテナンス仕入先・複写可能ﾌﾗｸﾞ
	
	
Sub asInitialize_TourokuCopy()
'************************************************************************
'*  関数名      : Sub asInitialize_TourokuCopy()
'*  機能概要    : 複写登録画面の初期処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'*              : Rev 14.6.6  表示制限用の変数追加 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	
	'--------------------------------------------------
	'前画面からの引継値を取得
	'--------------------------------------------------
	'--登録処理モード（遷移前画面）
	apintTourokuMode = Request.Form("hidTourokuMode")
	
	'--ワークテーブル作成日時（更新途中からの遷移時用）
	apstrWkCreateTime = Request.Form("hidInitialTime")
	
	'--発注分類設定単位
	apintHacchuBunruiTanni = CInt(Request.Form("hidHBTanni_Touroku"))
	
	'--店舗CD or 業態CD
	apintColumnCD = Request.Form("hidColumnCD_Touroku")
	
	'--店舗名 or 業態名
	apstrColumnNM = Request.Form("hidColumnNM")
	
	'--発注分類CD
	apintHacchuBunruiCD = Request.Form("hidHBCode_Touroku")
	
	'--発注分類名称
	apstrHacchuBunruiNM = Request.Form("txtHacchuBunruiNM_Layer")
	
	'--使用開始日
	If Cstr(Request.Form("Start_Day")) = "99" Then
	    apstrUseStartDay = "0000/00/00"
	Else
	    apstrUseStartDay = Request.Form("Start_Year") & "/" _
	                        & Request.Form("Start_Month") & "/" _
	                        & Request.Form("Start_Day")
    End If
    
    '--使用終了日
	If Cstr(Request.Form("End_Day")) = "99" Then
	    apstrUseEndDay = "9999/99/99"
	Else
	    apstrUseEndDay = Request.Form("End_Year") & "/" _
	                        & Request.Form("End_Month") & "/" _
	                        & Request.Form("End_Day")
	End If
	
	'--使用業務区分
	If Cstr(Request.Form("chkUse_Hacchu_Layer")) = "1" And Cstr(Request.Form("chkUse_Zaiko_Layer")) = "1" Then
	    apintShiyouGyomuKbn = P_CON_GYOMU_ZAIKO_HACCHU
	ElseIf Cstr(Request.Form("chkUse_Hacchu_Layer")) = "1" And Cstr(Request.Form("chkUse_Zaiko_Layer")) = "" Then
	    apintShiyouGyomuKbn = P_CON_GYOMU_HACCHU_ONLY
	ElseIf Cstr(Request.Form("chkUse_Hacchu_Layer")) = "" And Cstr(Request.Form("chkUse_Zaiko_Layer")) = "1" Then
	    apintShiyouGyomuKbn = P_CON_GYOMU_ZAIKO_ONLY
	End If
	
	'--OBメンテナンス権限・仕入先
	apOBMaintenance_ShiireFlg = Cint(Request.Form("OBMaintenance_ExistFlg"))
	
	'--OBメンテナンス権限・店舗
	apOBMaintenance_TenpoFlg = Cint(Request.Form("rdoTenpoSettei_Touroku")) 
	
	'--発注分類選択・仕入先　表示ﾌﾗｸﾞ（OBメンテナンスレイヤーで使用）
	apHBDispFlg_Shiiresaki = Cint(Request.Form("hidHBDispFlg_Shiiresaki"))
	
	
	'--Rev 14.6.6-----------------------------------------------------------
	'--発注分類選択の有無フラグ
	apExist_SiireFlg = Cint(Request.Form("ShiiresakiDisp_ExistFlg"))
	
	'--部門発注分類選択の有無フラグ
	apExist_BumonFlg = Cint(Request.Form("BumonDisp_ExistFlg"))
	'----------------------------------------------------------------------
	
	
	'--------------------------------------------------
	' クッキーの取得
	'--------------------------------------------------
	'--表示件数
	apintMaxCount     = cfTryCInt(Trim(CStr(Request("sel_MaxCount"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultMaxCount_CopyTouroku"))), 15))
	'--発注分類設定単位
	apintDefaultHBTanni   = cfTryCInt(Trim(CStr(Request("rdoHacchuBunruiTanni"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultHacchuBunruiTanni_CopyTouroku"))), 0))
	'--使用期間	
	apintUseEnd       = cfTryCInt(Trim(CStr(Request("chkUse_End"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultShiyouKikan_End_CopyTouroku"))), 0))
	apintUseNow       = cfTryCInt(Trim(CStr(Request("chkUse_Now"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultShiyouKikan_Now_CopyTouroku"))), 1))
	apintUseBefore    = cfTryCInt(Trim(CStr(Request("chkUse_Before"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultShiyouKikan_Before_CopyTouroku"))), 0))
	'--使用業務区分
	apintUseZaikoHacchu  = cfTryCInt(Trim(CStr(Request("chkUse_ZaikoHacchu"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultGyomuKbn_ZaikoHacchu_CopyTouroku"))), 1))
	apintUseHacchuOnly   = cfTryCInt(Trim(CStr(Request("chkUse_HacchuOnly"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultGyomuKbn_HacchuOnly_CopyTouroku"))), 1))
	apintUseZaikoOnly    = cfTryCInt(Trim(CStr(Request("chkUse_ZaikoOnly"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultGyomuKbn_ZaikoOnly_CopyTouroku"))), 1))
	
	'--------------------------------------------------
	' セレクトボックス用データを取得
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'--------------------------------------------------
	' 画面表示制御用データを取得
	'--------------------------------------------------
	'M_企業仕入先のデータを取得
	If Not(afGetOB_Shiire_CopyFlg(apOB_Shiire_CopyFlg)) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_ERROR_ELSE
		Exit Sub
	End If
	
	'発注分類表示制御使用フラグ取得 --Rev 14/6/6--
    If Not afGetHBDispCtrlFlg(apintHBDispFlg_Shiiresaki,apintHBDispFlg_Bumon) Then
        apintDefault_ErrCd = P_CON_ERR_CODE_ERROR_ELSE
        Exit Sub
    End If
    
End Sub

Function afGetOB_Shiire_CopyFlg(ByRef rintFlg)
'************************************************************************
'*  関数名      : Function afGetOB_Shiire_CopyFlg()
'*  機能概要    : M_企業仕入先からOBメンテ区分が「特定分類のみ可」のデータの有無取得
'*  引数        : ByRef rintFlg：OBメンテナンス仕入先・複写可能フラグ(OUT)
'*  備考        : 
'*  更新履歴　  : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterlist
    
    afGetOB_Shiire_CopyFlg = False
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " M_企業仕入先.OBﾒﾝﾃ区分 "
    xSql = xSql & " FROM M_企業仕入先 " 
    xSql = xSql & " WHERE "
    xSql = xSql & " M_企業仕入先.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND "
    xSql = xSql & " M_企業仕入先.OBﾒﾝﾃ区分 = 2 "  
    
    Select Case cfIsExistData_Param(xSql,xParameterList,"afGetOB_Shiire_CopyFlg(touroku_copy_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
	    Exit Function    
	Case SQL_DATA_NONE
		rintFlg      = 0
	Case Else
		'SQL_SUCCESS
		rintFlg      = 1
	End Select
    
    Set xParameterList = Nothing
    
    afGetOB_Shiire_CopyFlg = True        

End Function



%>
