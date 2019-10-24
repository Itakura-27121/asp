<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言	
	Dim apintDisplayCount		'表示件数
	Dim apintOutput             '出力順	
	Dim apstrGyomu_Or           '在庫・発注で使用
	Dim apstrGyomu_Hacchu       '発注でのみ使用
	Dim apstrGyomu_Zaiko        '在庫でのみ使用
	
Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************	
    
    Call csCollectOperationLog("初期表示")

	'--------------------------------------------------
	'【tgr520】変数初期化処理
	'--------------------------------------------------	

    '--------------------------------------------------	
	apintDisplayCount   = csLoadCookie("C_intDisplayCount",P_CON_MAXCOUNT_DEFAULT)
	apintOutput	        = csLoadCookie("C_intOutput",P_CON_OUTPUT_DEFAULT)
	apstrGyomu_Or       = csLoadCookie("C_strGyomu_Or","true")
	apstrGyomu_Hacchu   = csLoadCookie("C_strGyomu_Hacchu","true")	
	apstrGyomu_Zaiko    = csLoadCookie("C_strGyomu_Zaiko","false")
	
	If apstrGyomu_Or = "true" Then apstrGyomu_Or = "checked = chcked"
	If apstrGyomu_Hacchu = "true" Then apstrGyomu_Hacchu = "checked = chcked"
	If apstrGyomu_Zaiko = "true" Then apstrGyomu_Zaiko = "checked = chcked"    		

	'--------------------------------------------------
	'【tgr520】セレクトボックス・検索レイヤー用	
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
    	
	'当年当月度を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	'基点日を取得
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    
	' M_在庫ｺﾝﾄﾛｰﾙの存在チェック
    If Not afGetZaikoControl() Then
        apintDefault_ErrCd = 5
        Exit Sub
    End If
   
    '発注分類リストの存在チェック
    If Not cfIsExistHacchuBunrui_tg_List_Param2(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, agblnDebugMode, SESSION("PROCID")) Then
        apintDefault_ErrCd = 4
        Exit Sub
    End If
    
    '表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
    If apstrComType = CON_TENPO Then
        'M_中間企業管理チェック
        If Not afIsExistMChukanKigyoKanriByLogonKigyoTenpo() Then
	        apintDefault_ErrCd = 3
	        Exit Sub
        End If
    Else
        '店舗リストの存在チェック(M_中間企業管理チェックも含む)
        If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, agblnDebugMode) Then
	        apintDefault_ErrCd = 3
	        Exit Sub
        End If
    End If

    '在庫期間情報取得(期間外の場合はエラー)
    If Not afGetZaikoKikanInfo() Then
	    apintDefault_ErrCd = 6
	    Exit Sub
    End If

End Sub
%>

<%
'************************************************************************
'*  関数名      : Function afIsExistMChukanKigyoKanriByLogonKigyoTenpo()
'*  機能概要    : M_中間企業管理の存在チェック
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************	
Function afIsExistMChukanKigyoKanriByLogonKigyoTenpo()

    Dim xDBResult
	Dim xSql
	Dim xParameterList

    afIsExistMChukanKigyoKanriByLogonKigyoTenpo = False

    '--------------------------------------------------
	' M_在庫ｺﾝﾄﾛｰﾙの取得（使用業務区分の表示判断）
	'--------------------------------------------------	
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * "	
    xSql = xSql & " FROM [M_中間企業管理] WITH(NOLOCK) "
    xSql = xSql & " WHERE [中間企業CD] = ? "
    xSql = xSql & "   AND [中間企業店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ログイン企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)	'ログイン店舗CD:Numeric(4, 0)

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afIsExistMChukanKigyoKanriByLogonKigyoTenpo(meisai_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    	
    afIsExistMChukanKigyoKanriByLogonKigyoTenpo = True

End Function 
%>

<%
'************************************************************************
'*  関数名      : Function afGetZaikoControl()
'*  機能概要    : M_在庫ｺﾝﾄﾛｰﾙの取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************	
Function afGetZaikoControl()

    Dim xDBResult
	Dim xSql
	Dim xParameterList

    afGetZaikoControl = False

    '--------------------------------------------------
	' M_在庫ｺﾝﾄﾛｰﾙの取得
	'--------------------------------------------------	
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT [締年月] "	
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
    xSql = xSql & " WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ログイン企業CD:Numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "asInitialize_Meisai(meisai_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrZaikoShimeNengetsu = xDBResult.FirstData
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    	
    afGetZaikoControl = True

End Function 
%>

<%
'************************************************************************
'*  関数名      : Function afGetZaikoKikanInfo()
'*  機能概要    : 在庫期間情報の取得（在庫締月度開始日,当月在庫期間開始日,翌月在庫期間終了日)
'*  引数        : 無し
'*  戻り値      : True : 取得成功  ,  False : システム日付前日の時点で翌月在庫期間終了日を超過している場合
'*  備考        : 無し
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************	
Function afGetZaikoKikanInfo()

    Dim xTemp
    Dim xZaikoTougetsu
    Dim xZaikoYokugetsu

    afGetZaikoKikanInfo = False
    
    '在庫締月の月度開始日を求める
	Call csGetGetudoDate(apstrZaikoShimeNengetsu , apintKessanDay, apintGatsudoFlg, apstrZaikoShimeGetsuStartDay, xTemp)

    '当月在庫期間開始日と翌月在庫期間終了日を求める
    xZaikoTougetsu  = LEFT(cfFormatDateYMD(DateAdd("m" , 1 , apstrZaikoShimeNengetsu)) , 7)
    xZaikoYokugetsu = LEFT(cfFormatDateYMD(DateAdd("m" , 2 , apstrZaikoShimeNengetsu)) , 7)
	Call csGetGetudoDate(xZaikoTougetsu , apintKessanDay, apintGatsudoFlg, apstrTougetsuStartDay, xTemp)
	Call csGetGetudoDate(xZaikoYokugetsu, apintKessanDay, apintGatsudoFlg,                 xTemp, apstrYokugetsuEndDay)

    'システム日付前日の時点で、翌月在庫期間終了日を超過している場合は在庫期間エラーとする
    If cfFormatDateYMD(DateAdd("d",-1,Now())) > apstrYokugetsuEndDay Then
	    Exit Function
    End If

    afGetZaikoKikanInfo = True

End Function 
%>
