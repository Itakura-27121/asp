<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../fmf100/vbscriptConst.asp"-->
<%
'************************************************************************
'*  ファイル名　  : popKakunin.asp
'*  機能概要　　　: 必須項目確認ポップアップウィンドウ
'*  備考　　　　　: 
'*  更新履歴　    : 2009/11/09 Rev 9.11.09 新規作成  by 鈴木 
'*                : Rev 22.6.10  V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<base target="_top">
<title>必須項目確認</title>
</head>
<script language="JavaScript">
<!--

function winClose()
{
	top.window.close();
}

//-->
</script>

<%
	
	'定数宣言
	Const P_CON_WIDTH_TABLE  = 380	'項目表示表の横幅
	
	'変数宣言
	Dim apintErrCd			'エラーコード
	Dim apstrSysDate		'作成日時
	Dim apstrSelCd			'セレクトコード
	Dim apintComType		'ログイン者の企業区分
	Dim apintComType_Other	'相手の企業区分
	Dim apintWorkDataCnt	'ワークデータ件数
	Dim aparrWorkDataTbl()	'ワークデータ配列
	Dim apintSelDataCnt		'セレクトデータ件数
	Dim aparrSelDataTbl()	'セレクトデータ配列
	
	Call asMain	
	
Sub asMain

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'----------------------------------------------
	'　引数取得
	'----------------------------------------------
	'ワーク作成日時
	apstrSysDate = Trim(CStr(Request("hidSysDate")))
	'前画面での選択取引先
	apstrSelCd   = Trim(CStr(Request("hidSelCd")))
	If (apstrSelCd = "") Or (apstrSelCd = "NOSELECT") Then
		'選択コードが未選択の場合、0をセット
		apstrSelCd = "0"
	End If
	'自企業区分、取引先企業区分を設定
	Select Case Trim(CStr(Session("wk_ComType")))
		Case CON_HONBU, CON_TENPO
			apintComType = 3
			apintComType_Other = 0
		Case CON_SIIRE
			apintComType = 2
			apintComType_Other = 3
		Case Else
			apintComType = 6
			apintComType_Other = 2
	End Select
	
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	If cfConnectDatabase() = False Then
		'エラー
		Call csOutputLogTxt(err.number, "asMain(popKakunin.asp):DB接続エラー(" & err.Description & ")", "Error","fmf050")
		apintErrCd = 99
		Call asErr_HTML()
		Exit Sub
	End If
	
	'----------------------------------------------
	'　取引先一覧取得
	'----------------------------------------------
	If Not asSelectSelectCdList() Then
		'エラー
		Call cfCloseDatabase
		Call asErr_HTML()
		Exit Sub
	End If
	
	'----------------------------------------------
	'　ワークにデータ登録
	'----------------------------------------------
	If Not asInsertWorkData() Then
		'エラー
		Call cfCloseDatabase
		Call asErr_HTML()
		Exit Sub
	End If
	
	'----------------------------------------------
	'　登録したワークデータから表示用の一覧取得
	'----------------------------------------------
	If Not asSelectWorkDataList() Then
		'エラー
		Call cfCloseDatabase
		Call asErr_HTML()
		Exit Sub
	End If
	
	'HTML作成
	Call asCreate_HTML
	
	'DBクローズ
	Call cfCloseDatabase
	
End Sub
%>


<%
Function asSelectSelectCdList()
'************************************************************************
'*  関数名　　: asSelectSelectCdList() 
'*  版数　　　: 001
'*  機能概要　: 選択コードの一覧を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	asSelectSelectCdList = False
	
	'データを取得
	xSql = ""
	Select Case apintComType
		Case 2
			'仕入先ログイン時、企業リストから選択
			xSql = ""
			xSql = xSql & "SELECT M_企業.企業CD"
			xSql = xSql & "     , M_企業.企業略称"
			xSql = xSql & "  FROM M_企業選択"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業"
			xSql = xSql & "    ON M_企業選択.企業CD = M_企業.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業修正"
			xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
			xSql = xSql & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCd")
			xSql = xSql & "   AND M_企業修正.食の安心情報ｻｰﾋﾞｽ使用区分 = 1"
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       M_企業.企業CD"
		Case 6
			'メーカーログイン時、仕入先リストから選択
			xSql = ""
			xSql = xSql & "SELECT M_仕入先.仕入先CD"
			xSql = xSql & "     , M_仕入先.仕入先略称"
			xSql = xSql & "  FROM M_ﾒｰｶｰ仕入先"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_仕入先"
			xSql = xSql & "    ON M_ﾒｰｶｰ仕入先.関連仕入先CD = M_仕入先.仕入先CD"
			xSql = xSql & " WHERE M_ﾒｰｶｰ仕入先.AspitﾒｰｶｰCD = " & Session("wk_ComCd")
			xSql = xSql & " ORDER BY"
			xSql = xSql & "       M_仕入先.仕入先CD"
	End Select
	'SQL実行
	If xSql <> "" Then
		Select Case cfMkArraySearchData(xSql, apintSelDataCnt, aparrSelDataTbl, False)
			Case SQL_NG
				'エラー
				Response.Write(err.Description)
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "asSelectSelectCdList(popKakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
				Exit Function
			Case SQL_DATA_NONE
				'データ無し
				Select Case apintComType
					Case 2
						apintErrCd = 20
					Case 6
						apintErrCd = 21
				End Select
				Exit Function
		End Select
	Else
		apintSelDataCnt = 0
	End If
	
	'正常終了
	asSelectSelectCdList = True
End Function
%>


<%
Function asInsertWorkData()
'************************************************************************
'*  関数名　　: asInsertWorkData() 
'*  版数　　　: 001
'*  機能概要　: 選択コード、ログイン種別に応じてワークデータを作成する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xstrTorihikisakiCdCsv
	Dim xstrTorihikisakiKbn
	Dim apintTempCnt
	Dim aparrTempTbl()
	Dim xstrDisplayItemNameCsv

On Error Resume Next

	asInsertWorkData = False	
	
	'----------------------------------------------
	'　検索条件に使用するための取引先CSVを作成
	'----------------------------------------------
	xstrTorihikisakiCdCsv = ""
	If apintComType_Other <> 0 Then
		'仕入先、ﾒｰｶｰﾕｰｻﾞ
		xstrTorihikisakiKbn = CStr(apintComType_Other)
		If apstrSelCd <> "0" Then
			'選択取引先あり
			xstrTorihikisakiCdCsv = apstrSelCd
		Else
			'選択取引先無し
			For xIdx = 0 To apintSelDataCnt - 1
				If xIdx <> 0 Then
					xstrTorihikisakiCdCsv = xstrTorihikisakiCdCsv & ","
				End If
				xstrTorihikisakiCdCsv = xstrTorihikisakiCdCsv & aparrSelDataTbl(0, xIdx)
			Next
		End If
	Else
		'企業店舗ﾕｰｻﾞ
		apintComType_Other    = "3"
		xstrTorihikisakiKbn   = "3"
		xstrTorihikisakiCdCsv = CStr(Session("wk_ComCd"))
	End If
	
	'----------------------------------------------
	'　既にワークデータが存在するかをﾁｪｯｸ
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT COUNT(*)"
	xSql = xSql & "  FROM WM_FDB商品情報条件設定_項目設定"
	xSql = xSql & " WHERE SESSIONID  = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時   = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 取引先区分 = " & xstrTorihikisakiKbn
	If apstrSelCd = "0" Then
		xSql = xSql & "   AND 取引先CD = 0"
	Else
		xSql = xSql & "   AND 取引先CD IN (" & xstrTorihikisakiCdCsv & ")"
	End If
	xSql = xSql & "   AND 照会ﾌﾗｸﾞ   = 1"	
	Select Case cfMkArraySearchData(xSql, apintTempCnt, aparrTempTbl, False)
		Case SQL_NG
			'エラー
			Response.Write(err.Description)
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "asSelectSelectCdList(popKakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	If CInt(aparrTempTbl(0, 0)) <> 0 Then
		'既に存在する場合、そのデータを再利用する
		asInsertWorkData = True
		Exit Function
	End If
	
	'----------------------------------------------
	'　ワークデータを削除
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "DELETE"
	xSql = xSql & "  FROM WM_FDB商品情報条件設定_項目設定"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行	
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "asInsertWorkData(popKakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'----------------------------------------------
	'　常時表示項目名のCSVを作成
	'----------------------------------------------
	xstrDisplayItemNameCsv = ""
	For xIdx = 0 To UBound(agarrDiaplayItemName)
		If xIdx <> 0 Then
			xstrDisplayItemNameCsv = xstrDisplayItemNameCsv & ","
		End If
		xstrDisplayItemNameCsv = xstrDisplayItemNameCsv & "'" & agarrDiaplayItemName(xIdx) & "'"
	Next
	
	'----------------------------------------------
	'　ワークデータを作成
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO WM_FDB商品情報条件設定_項目設定"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 取引先CD"
	xSql = xSql & "     , 取引先区分"
	xSql = xSql & "     , ﾏｽﾀ識別CD"
	xSql = xSql & "     , 項目連番"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "     , 項目名"
	xSql = xSql & "     , 表示ﾌﾗｸﾞ"
	xSql = xSql & "     , 常時表示ﾌﾗｸﾞ"
	xSql = xSql & "     , 選択ﾌﾗｸﾞ"
	xSql = xSql & "     , 注釈ﾎﾟｯﾌﾟｱｯﾌﾟﾌﾗｸﾞ"
	xSql = xSql & "     , 照会ﾌﾗｸﾞ"
	xSql = xSql & ") "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     ,  " & apstrSelCd
	xSql = xSql & "     ,  " & apintComType_Other
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目連番"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.表示順"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目名"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , CASE WHEN TBL_必須項目設定.ﾏｽﾀ識別CD Is Not Null"
	xSql = xSql & "            THEN 1 ELSE 0 END"
	xSql = xSql & "     , CASE WHEN M_FDBﾏｽﾀ項目名管理.注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ Is Not Null AND M_FDBﾏｽﾀ項目名管理.注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ <> ''"
	xSql = xSql & "            THEN 1 ELSE 0 END"
	xSql = xSql & "     , 1"
    xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	xSql = xSql & "         UNION ALL "
	xSql = xSql & "        SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	xSql = xSql & "               )"
	xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT DISTINCT"
	xSql = xSql & "               ﾏｽﾀ識別CD"
	xSql = xSql & "             , 項目連番"
	xSql = xSql & "          FROM M_FDB商品情報条件設定_必須項目 WITH(NOLOCK)"
	xSql = xSql & "         WHERE 企業区分 = " & xstrTorihikisakiKbn
	xSql = xSql & "           AND 企業CD IN (" & xstrTorihikisakiCdCsv & ")"
	xSql = xSql & "       ) TBL_必須項目設定"
	xSql = xSql & "    ON M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = TBL_必須項目設定.ﾏｽﾀ識別CD"
	xSql = xSql & "   AND M_FDBﾏｽﾀ項目名管理.項目連番  = TBL_必須項目設定.項目連番"
	xSql = xSql & " WHERE M_FDBﾏｽﾀ項目名管理.項目名 NOT IN (" & xstrDisplayItemNameCsv & ")"
	'             ↓常時表示項目は別途抽出
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     ,  " & apstrSelCd
	xSql = xSql & "     ,  " & apintComType_Other
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目連番"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.表示順"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目名"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , CASE WHEN M_FDBﾏｽﾀ項目名管理.注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ Is Not Null AND M_FDBﾏｽﾀ項目名管理.注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ <> ''"
	xSql = xSql & "            THEN 1 ELSE 0 END"
	xSql = xSql & "     , 1"
    xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	xSql = xSql & "         UNION ALL "
	xSql = xSql & "        SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	xSql = xSql & "               )"
	xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
	xSql = xSql & " WHERE M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = 0"
	xSql = xSql & "   AND M_FDBﾏｽﾀ項目名管理.項目名 IN (" & xstrDisplayItemNameCsv & ")"
	'SQL実行	
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "asInsertWorkData(popKakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'正常終了
	asInsertWorkData = True
End Function
%>


<%
Function asSelectWorkDataList()
'************************************************************************
'*  関数名　　: asSelectWorkDataList() 
'*  版数　　　: 001
'*  機能概要　: 表示ワークデータの一覧を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	asSelectWorkDataList = False
	
	'ワークデータを取得
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       項目名"
	xSql = xSql & "     , ﾏｽﾀ識別CD"
	xSql = xSql & "     , 項目連番"
	xSql = xSql & "     , 注釈ﾎﾟｯﾌﾟｱｯﾌﾟﾌﾗｸﾞ"
	xSql = xSql & "     , 常時表示ﾌﾗｸﾞ"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "  FROM WM_FDB商品情報条件設定_項目設定"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "   AND (選択ﾌﾗｸﾞ  = 1 OR 常時表示ﾌﾗｸﾞ = 1)"
	xSql = xSql & "   AND 照会ﾌﾗｸﾞ = 1" 
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       常時表示ﾌﾗｸﾞ DESC"
	xSql = xSql & "     , ﾏｽﾀ識別CD"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "     , 項目連番"
	Select Case cfMkArraySearchData(xSql, apintWorkDataCnt, aparrWorkDataTbl, False)
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "asSelectWorkDataList(popKakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	'正常終了
	asSelectWorkDataList = True
End Function
%>

<%
Sub asCreate_HTML()
'************************************************************************
'*  関数名　　: asCreate_HTML() 
'*  版数　　　: 001
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xstrColor_Bk	'項目一覧の背景色
	Dim xstrColor_Font	'項目一覧の文字色
	
%>
<body style="text-align:center;">
<div id="divAll" style="width:<%= P_CON_WIDTH_TABLE%>px; height:100%; overflow-y:hidden; overflow-x:auto;">
	<table align="center" width="<%= (P_CON_WIDTH_TABLE - 15)%>px" height="100%" border="0" cellspacing="0" cellpadding="0">
	<%'******** 選択コード ********%>
	<%If apintComType <> 3 Then%>
	<tr height="50px">
		<td>
			<div id="divSel" style="width:<%= (P_CON_WIDTH_TABLE - 35)%>px; height:100%;">
				<table align="left" width="100%" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
				<tr>
					<td nowrap width="50px" align="left" class="tdHead">
						<font class="font01">
							<%
							Select Case apintComType
								Case 2
									Response.Write("企業")
								Case 6
									Response.Write("取引先")
							End Select
							%>
						</font>
					</td>
					<td>
						<select name="selMacroTax" style="width:100%" onchange="asOnChangeSelCd(this[this.selectedIndex].value);">
							<option value="NOSELECT" <%If apstrSelCd = "0" Then Response.Write("selected") End If%>>全て</option>
							<%For xIdx = 0 To apintSelDataCnt - 1%>
							<option value="<%= aparrSelDataTbl(0,xIdx)%>" <%If apstrSelCd = Trim(CStr(aparrSelDataTbl(0,xIdx))) Then Response.Write("selected") End If%>><%= aparrSelDataTbl(1,xIdx)%></option>
							<%Next%>
						</select>
					</td>
				</tr>
				</table>
			</div>
		</td>
	</tr>
	<%End If%>
	<%'******** ヘッダ ********%>
	<tr height="23px">
		<td>
			<div id="divTop" style="width:<%= (P_CON_WIDTH_TABLE - 35)%>px; height:100%;">
				<table align="left" width="100%" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
				<tr>
					<td nowrap align="center" class="tdHead">
						<font class="font01">項目</font>
					</td>
				</tr>
				</table>
			</div>
		</td>
	</tr>
	<%'******** 明細部 ********%>
	<tr>
		<td>
			<div id="divBottom" style="width:100%; height:100%; overflow:auto; overflow-x:hidden;">
				<table width="<%= (P_CON_WIDTH_TABLE - 35)%>px" cellspacing="1" cellpadding="1" border="1" bordercolor="black">
				<%If apintWorkDataCnt > 0 Then%>
				<%For xIdx = 0 To apintWorkDataCnt -1%>
				<tr>
					<%
					'背景色、フォント色を設定
					If CStr(aparrWorkDataTbl(4,xIdx)) <> "1" Then
						'常時表示以外の項目の場合
						Select Case CStr(aparrWorkDataTbl(1,xIdx))
							Case "0"
								xstrColor_Bk   = ItembgOff
								xstrColor_Font = "white"
							Case "1"
								xstrColor_Bk   = ITFbgOff
								xstrColor_Font = "white"
							Case "2"
								xstrColor_Bk   = NaiyakubgOff
								xstrColor_Font = "white"
							Case "3"
								xstrColor_Bk   = ImgfilebgOff
								xstrColor_Font = "white"
						End Select
					Else
						'常時表示項目の場合
						xstrColor_Bk   = "white"
						xstrColor_Font = "black"
					End If
					%>
					<td bgcolor="<%= xstrColor_Bk%>">
						<%If CStr(aparrWorkDataTbl(3,xIdx)) <> "1" Then%>
						<font color="<%= xstrColor_Font%>"><%= aparrWorkDataTbl(0,xIdx)%></font>
						<%Else%>
						<a href="javascript:asOnClickItemName(<%= aparrWorkDataTbl(1,xIdx)%>,<%= aparrWorkDataTbl(2,xIdx)%>);">
							<font color="<%= xstrColor_Font%>"><%= aparrWorkDataTbl(0,xIdx)%></font>
						</a>
						<%End If%>
					</td>
				</tr>
				<%Next%>
				<%End If%>
				</table>
			</div>
		</td>
	</tr>
	<%'******** 処理ボタン ********%>
	<tr height="50px">
		<td>
			<table width="100%" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<%If apintComType <> 3 Then%>
				<td width="50%" style="text-align:center; vertical-align:middle;">
					<input type="button" value="一時設定" style="width:100px;height:23px;background-color:tomato;color:white;" onclick="asOnClickConfig();">
				</td>
				<%End If%>
				<td width="*" style="text-align:center; vertical-align:middle;">
					<input type="button" value="閉じる" style="width:100px;height:23px;background-color:tomato;color:white;" onclick="winClose();">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<%'******** 再読込み用フォーム ********%>
	<form action="popKakunin.asp" method="POST" name="frmReload" action="_self">
		<input type="hidden" name="hidSysDate" value="<%= apstrSysDate%>">
		<input type="hidden" name="hidSelCd"   value="">
	</form>
</div>
</body>
</html>
<%'↓↓↓↓↓ Java Script ↓↓↓↓↓%>
<script language="javascript">
<!--

// 項目名リンク押下時処理
function asOnClickItemName(vMasterCd, vSeqCd)
{

	var url
	var option
	url = '../fmf110/pop.asp'
	url = url + '?SelID=' + vMasterCd;
	url = url + '&hidRenban=' + vSeqCd;
	option = 'width=1000,height=700,top=0,left=0,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'
	
    if(window.subWin)subWin.close();
	subWin = window.open(url,'_blank',option);
}

// 選択コード変更時処理
function asOnChangeSelCd(vSelCd)
{
	// 仕入先ログイン時、呼び出し元画面の変更処理を実行
	<%If apintComType = 2 Then%>
	// ポップアップ元画面の選択オブジェクトを取得
	var i
	var xObj = top.window.opener.document.frmMeisai.selKigyo;
	for (i = 0; i < xObj.length; i++) {
		if (vSelCd == xObj[i].value) {
			xObj[i].selected = true;
			xObj.onchange();
			break;
		}
	}
	<%End If%>
	
	// メーカーログイン時、呼び出し元画面の変更処理を実行
	<%If apintComType = 6 Then%>
	// ポップアップ元画面の選択オブジェクトを取得
	var xObj = top.window.opener.document.frmMeisai.selKigyo;
	xObj.value = vSelCd;
	<%End If%>
	
	// 再読込み実行
	document.frmReload.hidSelCd.value = vSelCd;
	document.frmReload.submit();
}

// 『一時設定』押下時処理
function asOnClickConfig()
{
	// 条件設定画面をポップアップ表示
	var url
	var option
	var xLeft
	var xTop
	url = '../fmf100/default.asp';
	url = url + '?hidShokaiflg=2';
	url = url + '&hidCreateData=<%= apstrSysDate%>';
	option = 'width=1150,height=700,';
	xLeft=window.screenLeft - 50;
	xTop=window.screenTop - 150;
	option = option + 'toolbar=no,menubar=no,scrollbars=no,'
	option = option + 'status=no,location=no,resizable=yes,left='+ xLeft + ',top=' + xTop
	
	if(window.subWin)subWin.close();
	subWin = window.open(url,'subWindow2',option)
	
	// ウィンドウを閉じる
	winClose();
}

-->
</script>
<%
End Sub
%>

<%
Sub asErr_HTML()
'************************************************************************
'*  関数名　　: asErr_HTML() 
'*  版数　　　: 001
'*  機能概要　: エラーメッセージ表示用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xstrMsg	'ﾒｯｾｰｼﾞ

	Select Case apintErrCd
		Case 20
			xstrMsg = "企業選択マスタが登録されていません。"
		Case 21
			xstrMsg = "関連仕入先マスタが登録されていません。"
		Case 99
			xstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select	
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center" height="60%">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xstrMsg%></strong></font></center>
		</td>
	</tr>
	<tr height="*">
		<td style="text-align:center; vertical-align:middle;">
			<input type="button" value="閉じる" style="width:120px;height:23px;background-color:tomato;color:white;" onclick="winClose();">
		</td>
	</tr>
	</table>
</body>
</html>
<% 
End Sub
%>