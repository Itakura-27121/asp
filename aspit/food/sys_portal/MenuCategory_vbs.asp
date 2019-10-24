<!-- Rev 12.9.25 MenuCategory_vbs.asp-->

<%
	'■変数宣言
	Dim agintCategory_ErrorCd			'エラーコード
	'defaultからの引継ぎ値
	Dim agintCategory_SystemId			'システムID
	Dim agintCategory_SystemLoginKbn	'システムログイン区分
	Dim agstrCategory_SessionLogonId	'ログオンID
	Dim aglngCategory_SessionKigyoCd	'ログオン企業CD
	Dim agintCategory_SessionTenpoCd	'ログオン店舗CD
	Dim agintCategory_SessionComType	'ログオン企業区分
	Dim agintCategory_SessionSSOFlag	'ｼﾝｸﾞﾙｻｲﾝｵﾝﾌﾗｸﾞ(0:通常ﾛｸﾞｵﾝ 1:ｼﾝｸﾞﾙｻｲﾝｵﾝ)
	
	'システムメニュー情報のリスト
	'  列0 : システムメニューID
	'  列1 : アイコン画像ファイル名(ON時)
	'  列2 : アイコン画像ファイル名(OFF時)
	'  列3 : コメント(マウスオーバー表示)
	Dim agarrCategory_SystemMenuList()
	
	'機能メニュー情報のリスト
	'  列0 : システムメニューID
	'  列1 : システムサブメニューID
	'  列2 : サブメニューのコメント(ヘッダ表示文字列)
	'  列3 : メニュー名
	'  列4 : LinkURL
	'  列5 : 起動方法(0:TOP起動、1:ﾌﾚｰﾑ内起動、2:POPｱｯﾌﾟ起動)
	'  列6 : パスワード有無区分(0:不要、1:必要)
	'  列7 : コメント(マウスオーバー表示)
	Dim agarrCategory_MenuList()
%>

<%
Function asCategoryMain()
'************************************************************************
'*  関数名		: Function asCategoryMain() 
'*  機能概要	: カテゴリ画面表示データ取得メイン処理
'*  引数		: 無し
'*  戻り値		: True:成功、False:失敗
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	
	asCategoryMain = False
	
	'---------------------------------------------
	' defaultからの引継ぎ値取得
	'---------------------------------------------
	agintCategory_SystemId       = CInt(Trim(CStr(Request("hidSystemId"))))
	agintCategory_SystemLoginKbn = CInt(Trim(CStr(Request("hidSystemLoginKbn"))))
	agstrCategory_SessionLogonId = Trim(CStr(Request("hidSessionLogonId")))
	aglngCategory_SessionKigyoCd = CLng(Trim(CStr(Request("hidSessionKigyoCd"))))
	agintCategory_SessionTenpoCd = CInt(Trim(CStr(Request("hidSessionTenpoCd"))))
	agintCategory_SessionComType = CInt(Trim(CStr(Request("hidSessionComType"))))
	agintCategory_SessionSSOFlag = CInt(Trim(CStr(Request("hidSessionSSOFlag"))))
	
	'DB接続
	If cfConnectDatabase = False Then
		agintCategory_ErrorCd = 99
		Exit Function
		Call asErrorHtml_Frame(agintCategory_SystemId, 99)
		Response.End()
	End If
	
	'---------------------------------------------
	' 表示用データ取得
	'---------------------------------------------
	If agintCategory_SystemId = SYS_PORTAL_ID_MYMENU Then
		'マイメニューリスト取得
		If afCategory_CreateMenuList_MyMenu() = False Then
			Call cfCloseDatabase
			Exit Function
		End If
	Else
		'通常機能メニューリスト取得
		If afCategory_CreateMenuList() = False Then
			Call cfCloseDatabase
			Exit Function
		End If
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
	'正常終了
	asCategoryMain = True
	
End Function
%>



<%
Function afCategory_CreateMenuList()
'************************************************************************
'*  関数名      : Function afCategory_CreateMenuList() 
'*  機能概要    : サブメニューリスト、機能メニューリストを作成する
'*  戻り値      : True:成功、False:失敗
'*  備考        : 
'*  更新履歴    : Rev 11.4.25 新規作成 by 鈴木
'*              : Rev 12.9.25 機能メニューのコメント取得
'*              :             重複メニューを非表示 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xCol
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	afCategory_CreateMenuList = False
	
	'-------------------------------------------------
	' 配列作成に必要な情報を取得
	'-------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       MNT_ｼｽﾃﾑﾒﾆｭｰ設定.ｼｽﾃﾑﾒﾆｭｰID"
	xSql = xSql & "     , MNT_ｼｽﾃﾑﾒﾆｭｰ設定.ｱｲｺﾝON画像"
	xSql = xSql & "     , MNT_ｼｽﾃﾑﾒﾆｭｰ設定.ｱｲｺﾝOFF画像"
	xSql = xSql & "     , MNT_ｼｽﾃﾑﾒﾆｭｰ設定.ｺﾒﾝﾄ"
	xSql = xSql & "     , MNT_ｼｽﾃﾑｻﾌﾞﾒﾆｭｰ設定.ｼｽﾃﾑｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & "     , MNT_ｼｽﾃﾑｻﾌﾞﾒﾆｭｰ設定.ｺﾒﾝﾄ"
	xSql = xSql & "     , IsNull(M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ, '')"
	xSql = xSql & "     , M_ﾒﾆｭｰ定義.LinkURL"
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xSql = xSql & "     , M_ﾒﾆｭｰ定義.ｽﾏｰﾄﾌｫﾝ起動区分"
	ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		xSql = xSql & "     , M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄ起動区分"
	Else
		xSql = xSql & "     , M_ﾒﾆｭｰ定義.PC起動区分"
	End If
	If Trim(Cstr(Session("Wk_ComType"))) = "4" Then
		xSql = xSql & "     , CASE WHEN M_ﾒﾆｭｰ使用権限管理.ﾒﾆｭｰID Is Null"
		xSql = xSql & "            THEN 0 ELSE 1 END AS 使用制限ﾌﾗｸﾞ"
	Else
		xSql = xSql & "     , 0 AS 使用制限ﾌﾗｸﾞ"
	End If
	xSql = xSql & "     , IsNull(M_ﾒﾆｭｰ定義.ｺﾒﾝﾄ, '')"
	xSql = xSql & "     , MNT_ｼｽﾃﾑﾒﾆｭｰ設定.表示順"
	xSql = xSql & "     , MNT_ｼｽﾃﾑｻﾌﾞﾒﾆｭｰ設定.表示順"
	xSql = xSql & "     , M_ﾒﾆｭｰ定義.表示順位"
	xSql = xSql & "  FROM (SELECT M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｼｽﾃﾑID"
	xSql = xSql & "             , M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号"
	xSql = xSql & "          FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               M_ﾒﾆｭｰ管理"
	xSql = xSql & "            ON M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号"
	xSql = xSql & "           AND M_ﾒﾆｭｰ管理.企業CD = " & aglngCategory_SessionKigyoCd
	xSql = xSql & "           AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & agstrCategory_SessionLogonId & "'"
	xSql = xSql & "         WHERE M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｼｽﾃﾑID = " & agintCategory_SystemId
	xSql = xSql & "           AND M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｼｽﾃﾑﾛｸﾞｲﾝ者区分 = " & agintCategory_SystemLoginKbn
	xSql = xSql & "       ) WK_対象ﾒﾆｭｰ"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_ﾒﾆｭｰ定義"
	xSql = xSql & "    ON WK_対象ﾒﾆｭｰ.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
	xSql = xSql & "   AND WK_対象ﾒﾆｭｰ.ｼｽﾃﾑID = M_ﾒﾆｭｰ定義.ｼｽﾃﾑID"
	If Trim(Cstr(Session("Wk_ComType"))) = "4" Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT DISTINCT GPID, ﾒﾆｭｰID, ｻﾌﾞﾒﾆｭｰID, LinkURL"
		xSql = xSql & "          FROM M_ﾒﾆｭｰ使用権限管理"
		xSql = xSql & "         WHERE 利用者区分 = 4"
		xSql = xSql & "           AND 企業CD = " & aglngCategory_SessionKigyoCd
		xSql = xSql & "           AND 店舗CD = " & agintCategory_SessionTenpoCd
		xSql = xSql & "         UNION "
		xSql = xSql & "        SELECT DISTINCT GPID, ﾒﾆｭｰID, ｻﾌﾞﾒﾆｭｰID, LinkURL"
		xSql = xSql & "          FROM M_ﾒﾆｭｰ使用権限管理"
		xSql = xSql & "         WHERE 利用者区分 = 4"
		xSql = xSql & "           AND 企業CD = " & aglngCategory_SessionKigyoCd
		xSql = xSql & "           AND 店舗CD = 0"
		xSql = xSql & "           AND NOT EXISTS (SELECT 'X'"
		xSql = xSql & "                             FROM M_ﾒﾆｭｰ使用権限管理"
		xSql = xSql & "                            WHERE 利用者区分 = 4"
		xSql = xSql & "                              AND 企業CD = " & aglngCategory_SessionKigyoCd
		xSql = xSql & "                              AND 店舗CD = " & agintCategory_SessionTenpoCd
		xSql = xSql & "                          )"
		xSql = xSql & "       ) M_ﾒﾆｭｰ使用権限管理"
		xSql = xSql & "    ON M_ﾒﾆｭｰ定義.GPID = M_ﾒﾆｭｰ使用権限管理.GPID"
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID = M_ﾒﾆｭｰ使用権限管理.ﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID = M_ﾒﾆｭｰ使用権限管理.ｻﾌﾞﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.LinkURL = M_ﾒﾆｭｰ使用権限管理.LinkURL"
	End If
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_未使用PGﾒﾆｭｰ"
	xSql = xSql & "    ON M_ﾒﾆｭｰ定義.GPID = M_未使用PGﾒﾆｭｰ.GPID"
	xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID = M_未使用PGﾒﾆｭｰ.ﾒﾆｭｰID"
	xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID = M_未使用PGﾒﾆｭｰ.ｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & "   AND M_ﾒﾆｭｰ定義.LinkURL = M_未使用PGﾒﾆｭｰ.LinkURL"
	xSql = xSql & "   AND M_未使用PGﾒﾆｭｰ.企業CD = " & aglngCategory_SessionKigyoCd
	xSql = xSql & "   AND M_未使用PGﾒﾆｭｰ.ﾕｰｻﾞID = '" & agstrCategory_SessionLogonId & "'"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       MNT_ｼｽﾃﾑﾒﾆｭｰ設定"
	xSql = xSql & "    ON M_ﾒﾆｭｰ定義.ｼｽﾃﾑID = MNT_ｼｽﾃﾑﾒﾆｭｰ設定.ｼｽﾃﾑID"
	xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ｼｽﾃﾑﾒﾆｭｰID = MNT_ｼｽﾃﾑﾒﾆｭｰ設定.ｼｽﾃﾑﾒﾆｭｰID"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       MNT_ｼｽﾃﾑｻﾌﾞﾒﾆｭｰ設定"
	xSql = xSql & "    ON M_ﾒﾆｭｰ定義.ｼｽﾃﾑID = MNT_ｼｽﾃﾑｻﾌﾞﾒﾆｭｰ設定.ｼｽﾃﾑID"
	xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ｼｽﾃﾑﾒﾆｭｰID = MNT_ｼｽﾃﾑｻﾌﾞﾒﾆｭｰ設定.ｼｽﾃﾑﾒﾆｭｰID"
	xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ｼｽﾃﾑｻﾌﾞﾒﾆｭｰID = MNT_ｼｽﾃﾑｻﾌﾞﾒﾆｭｰ設定.ｼｽﾃﾑｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & " WHERE M_ﾒﾆｭｰ定義.GPID = " & Trim(CStr(Session("wk_ComType")))
	xSql = xSql & "   AND M_未使用PGﾒﾆｭｰ.ﾒﾆｭｰID Is Null"
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ｽﾏｰﾄﾌｫﾝ起動区分 <> 9"
	ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄ起動区分 <> 9"
	Else
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.PC起動区分 <> 9"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       MNT_ｼｽﾃﾑﾒﾆｭｰ設定.表示順"
	xSql = xSql & "     , MNT_ｼｽﾃﾑｻﾌﾞﾒﾆｭｰ設定.表示順"
	xSql = xSql & "     , M_ﾒﾆｭｰ定義.表示順位"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			agintCategory_ErrorCd = 10
			Exit Function
		Case Else
			agintCategory_ErrorCd = 99
			Call csOutputLogTxt(err.number, "afCategory_CreateMenuList(MenuCategory_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "sys_portal")	
			Exit Function
	End Select
	
	'-------------------------------------------------
	' システムサブメニューの配列を作成する
	'-------------------------------------------------
	'最初の配列に追加
	Redim agarrCategory_SystemMenuList(3, 0)
	agarrCategory_SystemMenuList(0, 0) = Trim(CStr(xTempTbl(0, 0)))
	agarrCategory_SystemMenuList(1, 0) = Trim(CStr(xTempTbl(1, 0)))
	agarrCategory_SystemMenuList(2, 0) = Trim(CStr(xTempTbl(2, 0)))
	agarrCategory_SystemMenuList(3, 0) = Trim(CStr(xTempTbl(3, 0)))
	xCol = 0
	For xIdx = 0 To UBound(xTempTbl, 2)
		'サブメニューIDがブレイクしたら配列に追加
		If agarrCategory_SystemMenuList(0, xCol) <> Trim(CStr(xTempTbl(0, xIdx))) Then
			xCol = xCol+1
			Redim Preserve agarrCategory_SystemMenuList(3, xCol)
			agarrCategory_SystemMenuList(0, xCol) = Trim(CStr(xTempTbl(0, xIdx)))
			agarrCategory_SystemMenuList(1, xCol) = Trim(CStr(xTempTbl(1, xIdx)))
			agarrCategory_SystemMenuList(2, xCol) = Trim(CStr(xTempTbl(2, xIdx)))
			agarrCategory_SystemMenuList(3, xCol) = Trim(CStr(xTempTbl(3, xIdx)))
		End If
	Next
	
	'-------------------------------------------------
	' 機能メニューの配列を作成する
	'-------------------------------------------------
	'機能メニューを順次配列に追加
	For xIdx = 0 To UBound(xTempTbl, 2)
		Redim Preserve agarrCategory_MenuList(7, xIdx)
		agarrCategory_MenuList(0, xIdx) = Trim(CStr(xTempTbl(0, xIdx)))
		agarrCategory_MenuList(1, xIdx) = Trim(CStr(xTempTbl(4, xIdx)))
		agarrCategory_MenuList(2, xIdx) = Trim(CStr(xTempTbl(5, xIdx)))
		agarrCategory_MenuList(3, xIdx) = Trim(CStr(xTempTbl(6, xIdx)))
		agarrCategory_MenuList(4, xIdx) = Trim(CStr(xTempTbl(7, xIdx)))
		agarrCategory_MenuList(5, xIdx) = Trim(CStr(xTempTbl(8, xIdx)))
		agarrCategory_MenuList(6, xIdx) = Trim(CStr(xTempTbl(9, xIdx)))
		agarrCategory_MenuList(7, xIdx) = Trim(CStr(xTempTbl(10, xIdx)))
	Next
	
	'正常終了
	afCategory_CreateMenuList = True
	
End Function
%>

<%
Function afCategory_CreateMenuList_MyMenu()
'************************************************************************
'*  関数名		: Function afCategory_CreateMenuList_MyMenu() 
'*  機能概要	: サブメニューリスト、機能メニューリストを作成する(マイメニュー用)
'*  引数		: 無し
'*  戻り値		: True:成功、False:失敗
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	afCategory_CreateMenuList_MyMenu = False
	
	'-------------------------------------------------
	' システムサブメニューの配列を作成する
	'-------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT ｼｽﾃﾑﾒﾆｭｰID"
	xSql = xSql & "     , ｱｲｺﾝON画像"
	xSql = xSql & "     , ｱｲｺﾝOFF画像"
	xSql = xSql & "     , IsNull(ｺﾒﾝﾄ, '')"
	xSql = xSql & "  FROM MNT_ｼｽﾃﾑﾒﾆｭｰ設定"
	xSql = xSql & " WHERE ｼｽﾃﾑID = " & SYS_PORTAL_ID_MYMENU
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			agintCategory_ErrorCd = 10
			Exit Function
		Case Else
			agintCategory_ErrorCd = 99
			Call csOutputLogTxt(err.number, "afCategory_CreateMenuList_MyMenu(MenuCategory_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "sys_portal")	
			Exit Function
	End Select
	'最初の配列に追加
	Redim agarrCategory_SystemMenuList(3, 0)
	agarrCategory_SystemMenuList(0, 0) = Trim(CStr(xTempTbl(0, 0)))
	agarrCategory_SystemMenuList(1, 0) = Trim(CStr(xTempTbl(1, 0)))
	agarrCategory_SystemMenuList(2, 0) = Trim(CStr(xTempTbl(2, 0)))
	agarrCategory_SystemMenuList(3, 0) = Trim(CStr(xTempTbl(3, 0)))
	
	'-------------------------------------------------
	' 機能メニューの配列を作成する
	'-------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       M_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘID"
	xSql = xSql & "     , M_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘ名称"
	xSql = xSql & "     , M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ"
	xSql = xSql & "     , M_ﾒﾆｭｰ定義.LinkURL"
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xSql = xSql & "     , M_ﾒﾆｭｰ定義.ｽﾏｰﾄﾌｫﾝ起動区分"
	ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		xSql = xSql & "     , M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄ起動区分"
	Else
		xSql = xSql & "     , M_ﾒﾆｭｰ定義.PC起動区分"
	End If
	If Trim(Cstr(Session("Wk_ComType"))) = "4" Then
		xSql = xSql & "     , CASE WHEN M_ﾒﾆｭｰ使用権限管理.LinkURL Is Not Null"
		xSql = xSql & "            THEN 1 ELSE 0 END AS ﾊﾟｽﾜｰﾄﾞ有無区分"
	Else
		xSql = xSql & "     , 0 AS ﾊﾟｽﾜｰﾄﾞ有無区分"
	End If
	xSql = xSql & "     , M_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘ表示順"
	xSql = xSql & "     , M_ﾒﾆｭｰ定義.表示順位"
	xSql = xSql & "  FROM M_ﾏｲﾒﾆｭｰ設定"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_ﾒﾆｭｰ定義"
	xSql = xSql & "    ON M_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID    = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
	xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ｻﾌﾞﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.LinkURL   = M_ﾒﾆｭｰ定義.LinkURL"
	If Trim(Cstr(Session("Wk_ComType"))) = "4" Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT DISTINCT GPID, ﾒﾆｭｰID, ｻﾌﾞﾒﾆｭｰID, LinkURL"
		xSql = xSql & "          FROM M_ﾒﾆｭｰ使用権限管理"
		xSql = xSql & "         WHERE 利用者区分 = 4"
		xSql = xSql & "           AND 企業CD = " & aglngCategory_SessionKigyoCd
		xSql = xSql & "           AND 店舗CD = " & agintCategory_SessionTenpoCd
		xSql = xSql & "         UNION "
		xSql = xSql & "        SELECT DISTINCT GPID, ﾒﾆｭｰID, ｻﾌﾞﾒﾆｭｰID, LinkURL"
		xSql = xSql & "          FROM M_ﾒﾆｭｰ使用権限管理"
		xSql = xSql & "         WHERE 利用者区分 = 4"
		xSql = xSql & "           AND 企業CD = " & aglngCategory_SessionKigyoCd
		xSql = xSql & "           AND 店舗CD = 0"
		xSql = xSql & "           AND NOT EXISTS (SELECT 'X'"
		xSql = xSql & "                             FROM M_ﾒﾆｭｰ使用権限管理"
		xSql = xSql & "                            WHERE 利用者区分 = 4"
		xSql = xSql & "                              AND 企業CD = " & aglngCategory_SessionKigyoCd
		xSql = xSql & "                              AND 店舗CD = " & agintCategory_SessionTenpoCd
		xSql = xSql & "                          )"
		xSql = xSql & "       ) M_ﾒﾆｭｰ使用権限管理"
		xSql = xSql & "    ON M_ﾒﾆｭｰ定義.GPID      = M_ﾒﾆｭｰ使用権限管理.GPID"
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID    = M_ﾒﾆｭｰ使用権限管理.ﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID = M_ﾒﾆｭｰ使用権限管理.ｻﾌﾞﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.LinkURL   = M_ﾒﾆｭｰ使用権限管理.LinkURL"
	End If
	xSql = xSql & " WHERE M_ﾏｲﾒﾆｭｰ設定.企業CD =  " & aglngCategory_SessionKigyoCd
	xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.店舗CD =  " & agintCategory_SessionTenpoCd
	xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾕｰｻﾞID = '" & agstrCategory_SessionLogonId & "'"
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ｽﾏｰﾄﾌｫﾝ起動区分 <> 9"
	ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄ起動区分 <> 9"
	Else
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.PC起動区分 <> 9"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘ表示順"
	xSql = xSql & "     , M_ﾏｲﾒﾆｭｰ設定.ｶﾃｺﾞﾘ名称"
	xSql = xSql & "     , M_ﾒﾆｭｰ定義.表示順位"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			agintCategory_ErrorCd = 10
			Exit Function
		Case Else
			agintCategory_ErrorCd = 99
			Call csOutputLogTxt(err.number, "afCategory_CreateMenuList_MyMenu(MenuCqategory_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "sys_portal")	
			Exit Function
	End Select
	'配列作成
	For xIdx = 0 To UBound(xTempTbl, 2)
		Redim Preserve agarrCategory_MenuList(6, xIdx)
		agarrCategory_MenuList(0, xIdx) = "1"
		agarrCategory_MenuList(1, xIdx) = Trim(CStr(xTempTbl(0, xIdx)))
		agarrCategory_MenuList(2, xIdx) = Trim(CStr(xTempTbl(1, xIdx)))
		agarrCategory_MenuList(3, xIdx) = Trim(CStr(xTempTbl(2, xIdx)))
		agarrCategory_MenuList(4, xIdx) = Trim(CStr(xTempTbl(3, xIdx)))
		agarrCategory_MenuList(5, xIdx) = Trim(CStr(xTempTbl(4, xIdx)))
		agarrCategory_MenuList(6, xIdx) = Trim(CStr(xTempTbl(6, xIdx)))
	Next
	
	'正常終了
	afCategory_CreateMenuList_MyMenu = True
	
End Function
%>