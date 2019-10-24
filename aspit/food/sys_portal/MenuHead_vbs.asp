<!-- Rev 11.4.25 MenuHead_vbs.asp -->

<%
	'■変数宣言
	Dim agintHeader_ErrorCd			'エラーコード
	Dim agstrHeader_LogoFileNm		'企業ロゴファイル名
	Dim agstrHeader_MenuTitleFileNm	'メニュータイトルファイル名
	'defaultからの引継ぎ値
	Dim agintHeader_SystemId		'システムID
	Dim agintHeader_SystemLoginKbn	'システムログイン者区分
	Dim agstrHeader_SessionLogonId	'ログオンID
	Dim aglngHeader_SessionKigyoCd	'ログオン企業CD
	Dim agintHeader_SessionTenpoCd	'ログオン店舗CD
	Dim agintHeader_SessionComType	'ログオン企業区分
	Dim agintHeader_SessionSSOFlag	'ｼﾝｸﾞﾙｻｲﾝｵﾝﾌﾗｸﾞ(0:通常ﾛｸﾞｵﾝ 1:ｼﾝｸﾞﾙｻｲﾝｵﾝ)
	
	
	'システムメニュー情報のリスト
	' 列0 : システムID(Top:の場合空文字)
	' 列1 : アイコン画像ファイル名
	' 列2 : アイコンの添え字
	' 列3 : 押下時のリンク先
	' 列4 : カレントフラグ
	Dim agarrHeader_SystemMenuList()
	
%>

<%
Function afHeaderMain()
'************************************************************************
'*  関数名		: Function afHeaderMain() 
'*  機能概要	: ヘッダ画面表示データ取得メイン処理
'*  引数		: 無し
'*  戻り値		: True:成功、False:失敗
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	
	afHeaderMain = False
	
	'---------------------------------------------
	' defaultからの引継ぎ値取得
	'---------------------------------------------
	agintHeader_SystemId        = CInt(Trim(CStr(Request("hidSystemId"))))
	agintHeader_SystemLoginKbn  = CInt(Trim(CStr(Request("hidSystemLoginKbn"))))
	agstrHeader_SessionLogonId  = Trim(CStr(Request("hidSessionLogonId")))
	aglngHeader_SessionKigyoCd  = CLng(Trim(CStr(Request("hidSessionKigyoCd"))))
	agintHeader_SessionTenpoCd  = CInt(Trim(CStr(Request("hidSessionTenpoCd"))))
	agintHeader_SessionComType  = CInt(Trim(CStr(Request("hidSessionComType"))))
	agintHeader_SessionSSOFlag  = CInt(Trim(CStr(Request("hidSessionSSOFlag"))))
	agstrHeader_MenuTitleFileNm = Trim(CStr(Request("hidMenuTitleImage")))
	
	'DB接続
	If cfConnectDatabase = False Then
		agintHeader_ErrorCd = 99
		Exit Function
	End If
	
	'---------------------------------------------
	' 表示用データ取得
	'---------------------------------------------
	If Not afHeader_CreateSystemMenuList Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
	'正常終了
	afHeaderMain = True
	
End Function
%>

<%
Function afHeader_CreateSystemMenuList()
'************************************************************************
'*  関数名		: Function afHeader_CreateSystemMenuList() 
'*  機能概要	: システムメニューのリストを作成する
'*  引数		: 無し
'*  戻り値		: True:成功、False:失敗
'*  備考		: 
'*  更新履歴	: 2011/04/26 新規作成 by 鈴木
'*				: 2011/11/25 TOPボタン設定処理を修正 by 鈴木
'*				: Rev 18.7.23  No.18_014 ポータル機能強化 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xCol
	Dim xSql
	Dim xintOtherSystemSeniKbn	'他システム遷移区分
	Dim xTempTbl()
	Dim xTempCnt
	
	afHeader_CreateSystemMenuList = False
	
	'-------------------------------------------------
	' TOPボタンを追加 ※同時に企業ロゴ、ﾒﾆｭｰﾀｲﾄﾙFile名も取得
	'-------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT TOPﾎﾞﾀﾝ制御"
	xSql = xSql & "     , IsNull(TOPURL, '')"
	xSql = xSql & "     , IsNull(企業ﾛｺﾞ画像, '')"
	xSql = xSql & "     , IsNull(ｼｽﾃﾑﾀｲﾄﾙ画像, '')"
	xSql = xSql & "     , IsNull(他ｼｽﾃﾑ遷移区分, 0)"
	xSql = xSql & "  FROM M_環境設定_ﾎﾟｰﾀﾙ_基本設定"
	xSql = xSql & " WHERE 利用者区分 = " & agintHeader_SessionComType
	xSql = xSql & "   AND 企業CD     = " & aglngHeader_SessionKigyoCd
	xSql = xSql & "   AND ｼｽﾃﾑID     = " & agintHeader_SystemId
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_SUCCESS
			Redim agarrHeader_SystemMenuList(4, 0)
			agarrHeader_SystemMenuList(0, 0) = ""
			'TOPボタン設定
			Select Case Trim(xTempTbl(0, 0))
				Case "0" 'ASPIT既定
					agarrHeader_SystemMenuList(1, 0) = "ico_sm_top.gif"
					agarrHeader_SystemMenuList(2, 0) = "ＴＯＰ"
					agarrHeader_SystemMenuList(3, 0) = Application("portal")
				Case "1" 'URL指定
					agarrHeader_SystemMenuList(1, 0) = "ico_sm_top.gif"
					agarrHeader_SystemMenuList(2, 0) = "ＴＯＰ"
					agarrHeader_SystemMenuList(3, 0) = xTempTbl(1, 0)
					If agarrHeader_SystemMenuList(3, 0) = "" Then
						'指定が無ければ規定URLへ
						agarrHeader_SystemMenuList(3, 0) = Application("portal")
					End If
				Case "2" '閉じる
					agarrHeader_SystemMenuList(1, 0) = "ico_sm_exit.gif"
					agarrHeader_SystemMenuList(2, 0) = "閉じる"
					agarrHeader_SystemMenuList(3, 0) = ""
			End Select
			agarrHeader_SystemMenuList(4, 0) = "0"
			'ロゴ画像
			If xTempTbl(2, 0) <> "" Then
				agstrHeader_LogoFileNm = xTempTbl(2, 0)
			Else
				agstrHeader_LogoFileNm = G_CON_FILENM_ASPIT_LOGO
			End If
			'ﾒﾆｭｰﾀｲﾄﾙ画像
			If xTempTbl(3, 0) <> "" Then
				agstrHeader_MenuTitleFileNm = xTempTbl(3, 0)
			End If
			'他ｼｽﾃﾑ遷移区分
			xintOtherSystemSeniKbn = CInt(xTempTbl(4, 0))
			
		Case SQL_DATA_NONE
			'企業別設定が存在しない場合
			Redim agarrHeader_SystemMenuList(4, 0)
			agarrHeader_SystemMenuList(0, 0) = ""
			agarrHeader_SystemMenuList(1, 0) = "ico_sm_top.gif"
			agarrHeader_SystemMenuList(2, 0) = "ＴＯＰ"
			agarrHeader_SystemMenuList(3, 0) = Application("portal")
			agarrHeader_SystemMenuList(4, 0) = "0"
			agstrHeader_LogoFileNm = G_CON_FILENM_ASPIT_LOGO
			xintOtherSystemSeniKbn = 0
			
		Case Else
			agintHeader_ErrorCd = 99
			Call csOutputLogTxt(err.number, "afHeader_CreateSystemMenuList(MenuHead_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "sys_portal")	
			Exit Function
			
	End Select
	
	'ｼﾝｸﾞﾙｻｲﾝｵﾝかつ他ｼｽﾃﾑ遷移不可の場合、処理を抜ける
	If (xintOtherSystemSeniKbn = 1) And (agintHeader_SessionSSOFlag = 1) Then
		afHeader_CreateSystemMenuList = True
		Exit Function
	End If
	
	
	'-------------------------------------------------
	' マイメニューボタンを追加 ※初回リリース時には非表示
	'-------------------------------------------------
	'xSql = ""
	'xSql = xSql & "SELECT TOP 1 MNT_ｼｽﾃﾑ設定.ｼｽﾃﾑID"
	'xSql = xSql & "     , MNT_ｼｽﾃﾑ設定.ｱｲｺﾝ画像"
	'xSql = xSql & "     , MNT_ｼｽﾃﾑ設定.ｼｽﾃﾑ略称"
	'xSql = xSql & "     , '../../food/mymenu/my000/default.asp'  AS LinkURL"
	'If agintHeader_SystemId = SYS_PORTAL_ID_MYMENU Then
	'	xSql = xSql & "     , 1 AS ｶﾚﾝﾄﾌﾗｸﾞ"
	'Else
	'	xSql = xSql & "     , 0 AS ｶﾚﾝﾄﾌﾗｸﾞ"
	'End If
	'xSql = xSql & "  FROM MNT_ｼｽﾃﾑ設定"
	'xSql = xSql & "     , (SELECT *"
	'xSql = xSql & "          FROM M_ユーザ"
	'xSql = xSql & "         WHERE 企業CD =  " & aglngHeader_SessionKigyoCd
	'xSql = xSql & "           AND ﾕｰｻﾞID = '" & agstrHeader_SessionLogonId & "'"
	'xSql = xSql & "           AND ﾏｲﾒﾆｭｰ使用区分 <> 0"
	'xSql = xSql & "       ) M_ﾕｰｻﾞ"
	'xSql = xSql & " INNER JOIN"
	'xSql = xSql & "       M_ﾏｲﾒﾆｭｰ設定"
	'xSql = xSql & "    ON M_ﾕｰｻﾞ.企業CD = M_ﾏｲﾒﾆｭｰ設定.企業CD"
	'xSql = xSql & "   AND M_ﾕｰｻﾞ.店舗CD = M_ﾏｲﾒﾆｭｰ設定.店舗CD"
	'xSql = xSql & "   AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_ﾏｲﾒﾆｭｰ設定.ﾕｰｻﾞID"
	'xSql = xSql & " WHERE MNT_ｼｽﾃﾑ設定.ｼｽﾃﾑID = " & SYS_PORTAL_ID_MYMENU
	'xSql = xSql & " ORDER BY MNT_ｼｽﾃﾑ設定.表示順"
	''SQL実行
	'Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
	'	Case SQL_SUCCESS
	'		For xIdx = 0 To UBound(xTempTbl, 2)
	'			xCol = UBound(agarrHeader_SystemMenuList, 2)+1
	'			Redim Preserve agarrHeader_SystemMenuList(4, xCol)
	'			agarrHeader_SystemMenuList(0, xCol) = xTempTbl(0, xIdx)
	'			agarrHeader_SystemMenuList(1, xCol) = xTempTbl(1, xIdx)
	'			agarrHeader_SystemMenuList(2, xCol) = xTempTbl(2, xIdx)
	'			agarrHeader_SystemMenuList(3, xCol) = xTempTbl(3, xIdx)
	'			agarrHeader_SystemMenuList(4, xCol) = xTempTbl(4, xIdx)
	'		Next
	'		
	'	Case SQL_DATA_NONE
	'		
	'	Case Else
	'		agintHeader_ErrorCd = 99
	'		Call csOutputLogTxt(err.number, "afHeader_CreateSystemMenuList(MenuHead_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "sys_portal")	
	'		Exit Function
	'		
	'End Select
	
	
	'-------------------------------------------------
	' 機能ボタンを追加
	'-------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT WK_ｼｽﾃﾑ設定.ｼｽﾃﾑID"
	xSql = xSql & "     , WK_ｼｽﾃﾑ設定.ｱｲｺﾝ画像"
	xSql = xSql & "     , WK_ｼｽﾃﾑ設定.ｼｽﾃﾑ略称"
	xSql = xSql & "     , WK_ｼｽﾃﾑ設定.LinkURL"
	xSql = xSql & "     , WK_ｼｽﾃﾑ設定.ｶﾚﾝﾄﾌﾗｸﾞ"
	xSql = xSql & "  FROM (SELECT DISTINCT M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｼｽﾃﾑID"
	xSql = xSql & "             , MNT_ｼｽﾃﾑ設定.ｼｽﾃﾑ略称"
	xSql = xSql & "             , M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ情報1 AS LinkURL"
	xSql = xSql & "             , CASE WHEN IsNull(M_環境設定_ﾎﾟｰﾀﾙ_基本設定.ｼｽﾃﾑｱｲｺﾝ画像,'') = ''"
	xSql = xSql & "                    THEN MNT_ｼｽﾃﾑ設定.ｱｲｺﾝ画像"
	xSql = xSql & "                    ELSE M_環境設定_ﾎﾟｰﾀﾙ_基本設定.ｼｽﾃﾑｱｲｺﾝ画像"
	xSql = xSql & "                END AS ｱｲｺﾝ画像"
	xSql = xSql & "             , CASE WHEN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｼｽﾃﾑID = " & agintHeader_SystemId & " AND M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｼｽﾃﾑﾛｸﾞｲﾝ者区分 = " & agintHeader_SystemLoginKbn
	xSql = xSql & "                    THEN 1 ELSE 0"
	xSql = xSql & "                END AS ｶﾚﾝﾄﾌﾗｸﾞ"
	xSql = xSql & "             , MNT_ｼｽﾃﾑ設定.表示順"
	xSql = xSql & "             , M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｼｽﾃﾑﾛｸﾞｲﾝ者区分"
	xSql = xSql & "             , M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号"
	xSql = xSql & "          FROM M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               MNT_ｼｽﾃﾑ設定"
	xSql = xSql & "            ON M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｼｽﾃﾑID = MNT_ｼｽﾃﾑ設定.ｼｽﾃﾑID"
	xSql = xSql & "           AND MNT_ｼｽﾃﾑ設定.ｼｽﾃﾑID <> " & SYS_PORTAL_ID_MYMENU
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_環境設定_ﾎﾟｰﾀﾙ_基本設定"
	xSql = xSql & "                 WHERE 利用者区分 = " & agintHeader_SessionComType
	xSql = xSql & "                   AND 企業CD = " & aglngHeader_SessionKigyoCd
	xSql = xSql & "               ) M_環境設定_ﾎﾟｰﾀﾙ_基本設定"
	xSql = xSql & "            ON MNT_ｼｽﾃﾑ設定.ｼｽﾃﾑID = M_環境設定_ﾎﾟｰﾀﾙ_基本設定.ｼｽﾃﾑID"
    xSql = xSql & "         WHERE M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.機能ﾎﾟｰﾀﾙ存在ﾌﾗｸﾞ = 1"
	xSql = xSql & "       ) WK_ｼｽﾃﾑ設定"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT DISTINCT"
	xSql = xSql & "               WK_ﾕｰｻﾞ使用ﾒﾆｭｰ.ﾒﾆｭｰ番号"
	xSql = xSql & "          FROM (SELECT ﾒﾆｭｰ番号"
	xSql = xSql & "                  FROM M_ﾒﾆｭｰ管理"
	xSql = xSql & "                 WHERE 企業CD = " & aglngHeader_SessionKigyoCd
	xSql = xSql & "                   AND ﾕｰｻﾞID = '" & agstrHeader_SessionLogonId & "'"
	xSql = xSql & "               ) WK_ﾕｰｻﾞ使用ﾒﾆｭｰ"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               M_ﾒﾆｭｰ定義"
	xSql = xSql & "            ON WK_ﾕｰｻﾞ使用ﾒﾆｭｰ.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
	xSql = xSql & "           AND M_ﾒﾆｭｰ定義.ｼｽﾃﾑID <> " & SYS_PORTAL_ID_MYMENU
	xSql = xSql & "           AND M_ﾒﾆｭｰ定義.GPID = " & Trim(CStr(Session("wk_ComType")))
	xSql = xSql & "         WHERE NOT EXISTS (SELECT '' FROM M_未使用PGﾒﾆｭｰ"
    xSql = xSql & "                            WHERE M_未使用PGﾒﾆｭｰ.企業CD = " & aglngHeader_SessionKigyoCd
    xSql = xSql & "                              AND M_未使用PGﾒﾆｭｰ.ﾕｰｻﾞID = '" & agstrHeader_SessionLogonId & "'"
    xSql = xSql & "                              AND M_ﾒﾆｭｰ定義.GPID       = M_未使用PGﾒﾆｭｰ.GPID"
    xSql = xSql & "                              AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID     = M_未使用PGﾒﾆｭｰ.ﾒﾆｭｰID"
    xSql = xSql & "                              AND M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID  = M_未使用PGﾒﾆｭｰ.ｻﾌﾞﾒﾆｭｰID"
    xSql = xSql & "                              AND M_ﾒﾆｭｰ定義.LinkURL    = M_未使用PGﾒﾆｭｰ.LinkURL"
    xSql = xSql & "                          )"
	xSql = xSql & "        ) WK_使用可能ﾒﾆｭｰ番号"
	xSql = xSql & "     ON WK_ｼｽﾃﾑ設定.ﾒﾆｭｰ番号 = WK_使用可能ﾒﾆｭｰ番号.ﾒﾆｭｰ番号"
	xSql = xSql & "  ORDER BY"
	xSql = xSql & "        WK_ｼｽﾃﾑ設定.表示順"
	xSql = xSql & "      , WK_ｼｽﾃﾑ設定.ｼｽﾃﾑID"
	xSql = xSql & "      , WK_ｼｽﾃﾑ設定.ｼｽﾃﾑﾛｸﾞｲﾝ者区分"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_SUCCESS
			For xIdx = 0 To UBound(xTempTbl, 2)
				xCol = UBound(agarrHeader_SystemMenuList, 2)+1
				Redim Preserve agarrHeader_SystemMenuList(4, xCol)
				agarrHeader_SystemMenuList(0, xCol) = xTempTbl(0, xIdx)
				agarrHeader_SystemMenuList(1, xCol) = xTempTbl(1, xIdx)
				agarrHeader_SystemMenuList(2, xCol) = xTempTbl(2, xIdx)
				agarrHeader_SystemMenuList(3, xCol) = "../" & xTempTbl(3, xIdx)
				agarrHeader_SystemMenuList(4, xCol) = xTempTbl(4, xIdx)
			Next
			
		Case SQL_DATA_NONE
			
		Case Else
			agintHeader_ErrorCd = 99
			Call csOutputLogTxt(err.number, "afHeader_CreateSystemMenuList(MenuHead_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", "sys_portal")	
			Exit Function
			
	End Select
	
	
	'正常終了
	afHeader_CreateSystemMenuList = True
	
End Function	
%>

