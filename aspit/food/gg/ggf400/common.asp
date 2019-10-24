<!-- common.asp -->
<%
'************************************************************************
'*  ファイル名　: common.asp
'*  版数　　　　: 001
'*  機能概要　　: 共通定数値・共通関数
'*  備考　　　　:
'*  更新履歴　　: 2011/05/27 Ver 001 版数を001とする by 神田
'*  更新履歴　　: Rev 11.11.1 帳残調整バグ修正 by 神田
'************************************************************************
%>

<%
Dim P_CON_STYLESHEET
Dim P_CON_TABLE_BORDERCOLOR
Dim P_CON_TABLE_BORDERCOLORDARK
Dim P_CON_TABLE_BORDERCOLORLIGHT
Dim P_CON_TABLE_TITLE
Dim P_CON_TABLE_FIELD
Dim P_CON_TABLE_SUBFIELD
Dim P_CON_TABLE_TITLE_SEARCH

	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		P_CON_STYLESHEET = GG_STYLESHEET
		P_CON_TABLE_BORDERCOLOR = GG_TABLE_BORDERCOLOR
		P_CON_TABLE_BORDERCOLORDARK = GG_TABLE_BORDERCOLORDARK 
		P_CON_TABLE_BORDERCOLORLIGHT = GG_TABLE_BORDERCOLORLIGHT
		P_CON_TABLE_TITLE = GG_TABLE_TITLE
		P_CON_TABLE_FIELD = GG_TABLE_FIELD
		P_CON_TABLE_SUBFIELD = GG_TABLE_SUBFIELD
		P_CON_TABLE_TITLE_SEARCH = GG_TABLE_TITLE_SEARCH
	Else
		'企業ﾛｸﾞｲﾝ時
		P_CON_STYLESHEET = ORDER_STYLESHEET
		P_CON_TABLE_BORDERCOLOR = ORDER_TABLE_BORDERCOLOR
		P_CON_TABLE_BORDERCOLORDARK = ORDER_TABLE_BORDERCOLORDARK
		P_CON_TABLE_BORDERCOLORLIGHT = ORDER_TABLE_BORDERCOLORLIGHT
		P_CON_TABLE_TITLE = ORDER_TABLE_TITLE
		P_CON_TABLE_FIELD = ORDER_TABLE_FIELD
		P_CON_TABLE_SUBFIELD = "LightBlue"
		P_CON_TABLE_TITLE_SEARCH = ORDER_TABLE_TITLE_SEARCH
	End If
%>

<%
Function afSetMiraiChouzan(vShiireCd , vShokuzaiCd , vShoumiKigen , vLotNo , vEigyoushoCd , vKigyoCd , vTaishoubi , _
                            ByRef rTourokuCount , ByRef rChouzanDate , vChouzanFlg , vOldTanaoroshi)
'************************************************************************
'*  関数名　　: Function afSetMiraiChouzan()
'*  版数　　　: 001
'*  機能概要　: 未来分の帳残ﾃﾞｰﾀの調整処理
'*  引数　　　: vShiireCd     : 仕入先CD　apstrWorkData(P_CON_SHIIRE_CD,vIdx)
'*  　　　　　: vShokuzaiCd   : 業者食材CD　apstrWorkData(P_CON_G_SHOKU_CD,vIdx)
'*  　　　　　: vShoumiKigen  : 賞味期限　apstrWorkData(P_CON_SHOUMIKIGEN,vIdx)
'*  　　　　　: vLotNo        : ﾛｯﾄ番号　apstrWorkData(P_CON_LOT_NO,vIdx)
'*  　　　　　: vEigyoushoCd  : 営業所CD　apstrWorkData(P_CON_EIGYO_CD,vIdx)
'*  　　　　　: vKigyoCd      : 企業CD　apstrWorkData(P_CON_KIGYO_CD,vIdx)
'*  　　　　　: vTaishoubi    : 年月日(対象日)　apstrWorkData(P_CON_TAISHOUBI,vIdx)
'*  　　　　　: rTourokuCount : 登録する数量
'*  　　　　　: rChouzanDate  : 登録する帳残年月日
'*  　　　　　: vChouzanFlg   : 帳残ﾌﾗｸﾞ(0:入庫・出庫による帳残調整  1:棚卸による帳残調整)
'*  　　　　　: vOldTanaoroshi: 前回棚卸数
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xEigyoCd
Dim xOldChouzanDate
Dim xOldTanaoroshi
Dim xChouzanDate
Dim xChouzanCount
Dim xFutureSum
Dim xRironZan
Dim xCount

	'初期値設定
	afSetMiraiChouzan = False
	rTourokuCount = ""
	rChouzanDate  = ""

	'ﾛｸﾞｲﾝ営業所の設定
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時,ﾛｸﾞｲﾝ営業所CDをｾｯﾄ
		xEigyoCd = Session("wk_BrcCd")
	Else
		'企業ﾛｸﾞｲﾝ時,ﾜｰｸの値を営業所CDにｾｯﾄ
		xEigyoCd = vEigyoushoCd
	End If


	'**① G_卸在庫帳残Fから、直近の過去年月日を取得 ************
	If Cstr(vChouzanFlg) = "1" Then
		'棚卸による帳残調整時は引数の年月日を設定
		xOldChouzanDate = vTaishoubi
		xOldTanaoroshi  = vOldTanaoroshi
	Else
		'入庫・出庫などによる帳残調整時はﾃﾞｰﾀを取得
		xSql = ""
		xSql = xSql & " SELECT TOP(1) 年月日,理論残"
		xSql = xSql & "   FROM G_卸在庫帳残F"
		xSql = xSql & "  WHERE 仕入先CD = " & vShiireCd
		xSql = xSql & "    AND 業者食材CD = '" & vShokuzaiCd & "'"
		xSql = xSql & "    AND 賞味期限 = '" & vShoumiKigen & "'"
		xSql = xSql & "    AND ﾛｯﾄ番号 = '" & vLotNo & "'"
		xSql = xSql & "    AND 営業所CD = " & vEigyoushoCd
		xSql = xSql & "    AND 企業CD = " & vKigyoCd
		xSql = xSql & "    AND 年月日 < '" & vTaishoubi & "'"
		xSql = xSql & "  ORDER BY 年月日 DESC"
		Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(Err.number, "afSetMiraiChouzan(common.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Exit Function
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
				'ﾃﾞｰﾀ無し時は最小値をｾｯﾄ
				xOldChouzanDate = "0000/00/00"
				xOldTanaoroshi  = 0
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有り
				xOldChouzanDate = xData(0,0)
				xOldTanaoroshi  = xData(1,0)
		End Select
	End If

	'**② G_卸在庫帳残Fから、直近の未来年月日(帳残ﾃﾞｰﾀ)を取得 ************
	xSql = ""
	xSql = xSql & " SELECT TOP(1) 年月日,理論残"
	xSql = xSql & "   FROM G_卸在庫帳残F"
	xSql = xSql & "  WHERE 仕入先CD = " & vShiireCd
	xSql = xSql & "    AND 業者食材CD = '" & vShokuzaiCd & "'"
	xSql = xSql & "    AND 賞味期限 = '" & vShoumiKigen & "'"
	xSql = xSql & "    AND ﾛｯﾄ番号 = '" & vLotNo & "'"
	xSql = xSql & "    AND 営業所CD = " & vEigyoushoCd
	xSql = xSql & "    AND 企業CD = " & vKigyoCd
	xSql = xSql & "    AND 年月日 > '" & xOldChouzanDate & "'"
	xSql = xSql & "  ORDER BY 年月日"
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afSetMiraiChouzan(common.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し時は調整処理不要→処理終了
			afSetMiraiChouzan = True
			Exit Function
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
			xChouzanDate = xData(0,0)
			xRironZan    = xData(1,0)
	End Select

	'**③ G_卸在庫入出庫Fから、該当範囲の合計数量を取得 ************
	xSql = ""
	xSql = xSql & " SELECT SUM(ISNULL(G_卸在庫入出庫F.数量,0))"
	xSql = xSql & "   FROM G_卸在庫入出庫F"
	'M_食材在庫情報_卸をJOIN(在庫管理区分2を見るため)
	xSql = xSql & "   LEFT JOIN (SELECT M_食材在庫情報_卸.業者CD"
	xSql = xSql & "                    ,M_食材在庫情報_卸.業者食材CD"
	If Cstr(Trim(vKigyoCd)) <> "0" Then
		xSql = xSql & "                    ,M_食材在庫情報_卸.企業CD"
	End If
	xSql = xSql & "                    ,M_食材在庫情報_卸.在庫管理区分2"
	xSql = xSql & "                FROM M_食材在庫情報_卸"
	xSql = xSql & "               GROUP BY M_食材在庫情報_卸.業者CD"
	xSql = xSql & "                       ,M_食材在庫情報_卸.業者食材CD"
	If Cstr(Trim(vKigyoCd)) <> "0" Then
		xSql = xSql & "                       ,M_食材在庫情報_卸.企業CD"
	End If
	xSql = xSql & "                       ,M_食材在庫情報_卸.在庫管理区分2"
	xSql = xSql & "             ) M_食材在庫情報_卸"
	xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = G_卸在庫入出庫F.仕入先CD"
	xSql = xSql & "    AND M_食材在庫情報_卸.業者食材CD = G_卸在庫入出庫F.業者食材CD"
	If Cstr(Trim(vKigyoCd)) <> "0" Then
		xSql = xSql & "    AND M_食材在庫情報_卸.企業CD = G_卸在庫入出庫F.企業CD"
	End If
	xSql = xSql & "  WHERE G_卸在庫入出庫F.仕入先CD = " & vShiireCd
	xSql = xSql & "    AND G_卸在庫入出庫F.業者食材CD = '" & vShokuzaiCd & "'"
	xSql = xSql & "    AND G_卸在庫入出庫F.賞味期限 = '" & vShoumiKigen & "'"
	xSql = xSql & "    AND G_卸在庫入出庫F.ﾛｯﾄ番号 = '" & vLotNo & "'"
	xSql = xSql & "    AND CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0 THEN G_卸在庫入出庫F.営業所CD ELSE 0 END"
	xSql = xSql & "        = "
	xSql = xSql & "        CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0 THEN " & xEigyoCd & " ELSE 0 END"
	If Cstr(Trim(vKigyoCd)) <> "0" Then
	'企業単位の場合のみ、企業CDを条件に
		xSql = xSql & "    AND G_卸在庫入出庫F.企業CD = " & vKigyoCd
	End If
	xSql = xSql & "    AND G_卸在庫入出庫F.年月日 > '" & xOldChouzanDate & "'"
	xSql = xSql & "    AND G_卸在庫入出庫F.年月日 <= '" & xChouzanDate & "'"
	xSql = xSql & "    AND G_卸在庫入出庫F.ﾃﾞｰﾀ種別 <> 'C'"
	xSql = xSql & "  GROUP BY G_卸在庫入出庫F.仕入先CD"
	xSql = xSql & "          ,G_卸在庫入出庫F.業者食材CD"
	xSql = xSql & "          ,G_卸在庫入出庫F.賞味期限"
	xSql = xSql & "          ,G_卸在庫入出庫F.ﾛｯﾄ番号"
	xSql = xSql & "          ,CASE WHEN M_食材在庫情報_卸.在庫管理区分2 = 0 THEN G_卸在庫入出庫F.営業所CD ELSE 0 END"
	If Cstr(Trim(vKigyoCd)) <> "0" Then
		xSql = xSql & "          ,G_卸在庫入出庫F.企業CD"
	End If
	Select Case cfGetSearchData(xSql,xFutureSum,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afSetMiraiChouzan(common.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			xFutureSum = 0
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
	End Select

	'**④ G_卸在庫入出庫Fから、帳残調整数を取得 ************
	xSql = ""
	xSql = xSql & " SELECT 数量"
	xSql = xSql & "   FROM G_卸在庫入出庫F"
	xSql = xSql & "  WHERE 仕入先CD = " & vShiireCd
	xSql = xSql & "    AND 業者食材CD = '" & vShokuzaiCd & "'"
	xSql = xSql & "    AND 賞味期限 = '" & vShoumiKigen & "'"
	xSql = xSql & "    AND ﾛｯﾄ番号 = '" & vLotNo & "'"
	xSql = xSql & "    AND ﾃﾞｰﾀ種別 = 'C'"
	xSql = xSql & "    AND ﾃﾞｰﾀ区分 = 4"
	xSql = xSql & "    AND 営業所CD = " & vEigyoushoCd
	xSql = xSql & "    AND 企業CD = " & vKigyoCd
	xSql = xSql & "    AND 年月日 = '" & xChouzanDate & "'"
	Select Case cfGetSearchData(xSql,xChouzanCount,False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.number, "afSetMiraiChouzan(common.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			xChouzanCount = 0
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
	End Select


	'**⑤ 合計数量と理論残を比較 ************
	'登録する帳残数量 = 未来棚卸数 - (前回棚卸数 + 対象期間の合計数)
	xCount = Ccur(xRironZan) - (Ccur(xOldTanaoroshi) + Ccur(xFutureSum))
	If Ccur(xCount) = Ccur(xChouzanCount) Then
	'登録する帳残数量と未来帳残数が同じ場合は調整処理不要→処理終了
		afSetMiraiChouzan = True
		Exit Function
	Else
	'異なる場合は、調整数量をG_卸在庫入出庫Fに更新処理
		'登録する数量ｾｯﾄ
		rTourokuCount = Ccur(xCount)
		'登録する日付ｾｯﾄ
		rChouzanDate  = xChouzanDate
	End If

'	'**⑤ 合計数量と理論残を比較 ************
'	If Ccur(xFutureSum) = Ccur(xRironZan) Then
'	'同じ場合は調整処理不要→処理終了
'		afSetMiraiChouzan = True
'		Exit Function
'	Else
'	'異なる場合は、調整数量をG_卸在庫入出庫Fに更新処理
'		'登録する数量ｾｯﾄ
'		rTourokuCount = Ccur(xChouzanCount) + (Ccur(xRironZan) - Ccur(xFutureSum))
'		'登録する日付ｾｯﾄ
'		rChouzanDate  = xChouzanDate
'	End If
	
	afSetMiraiChouzan = True
	
End Function
%>