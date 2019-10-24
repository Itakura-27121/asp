<!-- Rev 16.10.6 meisai.asp -->
<%
Response.Charset = "Shift_JIS"
	'■定数宣言
    'A_日別ｺﾒﾝﾄF
    Const P_CON_INPUT_COMMENT_LIMIT = 600 'コメント入力可能文字数
	
	'■変数宣言	
	Dim apintMeisai_ShimeDay        '締日
	Dim apintMeisai_GatsudoFlag     '月度ﾌﾗｸﾞ
	Dim apstrMeisai_KitenDay		'基点日
	Dim apstrMeisai_DefGetsudo      '初期表示年月度
	Dim apstrMeisai_DefDay          '初期表示年月日


Function afGetKoguchiSetting()
'************************************************************************
'*  関数名　　	: Function afGetKoguchiSetting() 
'*  機能概要　	: 小口現金基本マスタの設定値を取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'*				: Rev 16.10.6 No.16_050 売上カレンダーコメント入力数の拡大対応 by 力久
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xintShimeD		'締日
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xstrGetsudo
	
	afGetKoguchiSetting = False
	
	'--------------------------------------------
	' 小口現金基本マスタ情報を取得
	'--------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 締日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_小口現金基本 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCd")))

	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKoguchiSetting(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
			apintPortal_ErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintPortal_ErrorCd = 1
			Exit Function
	End Select
		
	'取得情報をセット
	xintShimeD    = cint(cfNullToZero(xarrTempTbl(0,0)))              '締日
	xintGetudoFlg = cint(cfNullToZero(xarrTempTbl(1,0)))              '月度ﾌﾗｸﾞ
	
	'初期表示年月日をセット
	apstrMeisai_DefDay      = Format(cfSetDatetime(), "yyyy/mm/dd")
	
	'月度を取得
	Call csGetGetudo(cfSetDatetime(), xintShimeD ,xintGetudoFlg, xstrGetsudo)
		
	'共通変数に格納
	apintMeisai_ShimeDay    = xintShimeD
	apintMeisai_GatsudoFlag = xintGetudoFlg
	apstrMeisai_DefGetsudo  = xstrGetsudo
	
	'正常終了
	afGetKoguchiSetting = True
	
End Function
%>

