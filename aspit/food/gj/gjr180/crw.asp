<%@ Language=VBScript %>
<%Option Explicit%>
<%
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票出力
'*  備考        : 
'*  更新履歴    : 2009/02/18 Ver 001 版数を001とする by 鈴木
'*              : 2010/03/15 Ver 002 SVF化対応  by Oba
'*              : 2010/11/18 Ver 003 ロケーション対応 by 鈴木
'*              : Rev 12.8.1 [バックアップセンター] bkcenter.aspからの呼び出し時、
'*              :            gjp180.exeの代わりにgjp290.exeを呼び出すように修正 by 吉村
'*              : Rev 18.5.7 No.18_020  ルート別ピッキングリストの検索条件項目追加と帳票改修について(s-851) by 矢俣
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示
var subWin	//ｽﾃｰﾀｽｳｨﾝﾄﾞｳのｵﾌﾞｼﾞｪｸﾄ
function csOpenStatusWin(xSession, xCreDate, xCount, xExeData, xStyle) {
	var url		//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示URL
	var option	//ｳｨﾝﾄﾞｳｵﾌﾟｼｮﾝ
	var intLeft	//ｳｨﾝﾄﾞｳ左位置
	var intTop	//ｳｨﾝﾄﾞｳ上位置

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
	
	url = '../../common/status.asp';
	url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle;

	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	
	subWin = window.open(url, 'subWindow', option)
}

//ｺﾏﾝﾄﾞﾎﾞﾀﾝを使用可に設定
function CommandBtnEnable()
{
	parent.fraCommand.imgPreview.removeAttribute("disabled");
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

//ｽﾃｰﾀｽｳｨﾝﾄﾞｳが呼び出す画面更新用関数
function csExecute(xFlg){
	switch (xFlg)
	{
		case 100:	//データ検索正常終了
			document.frmSyuturyoku.hidPhase.value = "1";
			break;
		case 998:	//データなし
			document.frmSyuturyoku.hidPhase.value = "999";
			document.frmSyuturyoku.hidErrCd.value = "1";
			break;
		case 999:	//データベースエラー
			document.frmSyuturyoku.hidPhase.value = "999";
			document.frmSyuturyoku.hidErrCd.value = "99";
	}
	document.frmSyuturyoku.submit();
}

-->
</script>

<%
	'Response.Buffer = True
	
	'■定数
	'ｽﾃｰﾀｽｳｨﾝﾄﾞｳ更新時間間隔
	Const STATUS_UPD_PERSEC = 5
	
	'変数宣言
	Dim apstrSysDateTime	'作成日時
	
	'メイン
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名		: Sub asMain() 
'*  版数		: 001
'*  機能概要	: メイン処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2009/02/18 Ver 001 版数を001とする  by 鈴木
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	Session("PROCID") = "GJR180"
	
	'フェーズ別処理
	Select Case CInt(Request("hidPhase"))
		'▽▽▽ ワークテーブル作成 ▽▽▽
		Case 0
			'現在の日時を取得
			apstrSysDateTime  = cfSetDatetime
			
			' 操作監視履歴に開始を記録
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteLog(True, apstrSysDateTime)
			End If
	
			'VBExeを開始し、ﾜｰｸﾃｰﾌﾞﾙ作成
			Call asVbExeStart
		
		'▽▽▽ 帳票出力 ▽▽▽
		Case 1		'☆レポート表示
			'引継値を取得
			apstrSysDateTime  = Request("hidDateTime")
			
			'レポート表示
			Call asReportHTML
		
		'▽▽▽ エラー処理 ▽▽▽
		Case 999	'☆エラー処理
			'引継値を取得
			apstrSysDateTime  = Request("hidDateTime")
			
			'操作監視履歴(検索終了)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(True, apstrSysDateTime)
			End If
			
			'ｴﾗｰ画面表示
			asDisplayMsg(request("hidErrCd"))
			
	End Select
	
%>
<body>
<form action="crw.asp" method="post" name="frmSyuturyoku" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidDateTime" value="<%=apstrSysDateTime%>">
	<input type="hidden" name="hidErrCd">
	<input type="hidden" name="hidPage" value="<%=request("hidPage")%>">
	<input type="hidden" name="hidDate" value="<%=request("hidDate")%>">
	<input type="hidden" name="hidTime" value="<%=request("hidTime")%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asVbExeStart
'************************************************************************
'*  関数名		: Sub asVbExeStart() 
'*  版数		: 002
'*  機能概要	: VBExeを開始し、ワークテーブルの作成を行う
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		: VB(gjp180.exe)にて処理実行
'*  更新履歴	: 2009/02/18 Ver 001 版数を001とする by 鈴木
'*				: 2010/11/18 Ver 002 ロケーション対応 by 鈴木
'*				: Rev 12.8.1 [バックアップセンター] bkcenter.aspからの呼び出し時、
'*				:            gjp180.exeの代わりにgjp290.exeを呼び出すように修正 by 吉村
'************************************************************************
	Dim strExe
	
	'gjp180.exe に渡すパラメータ作成
	If Request("bkcenter") = "1" Then
		strExe = "gjp290.exe"
	Else
		strExe = "gjp180.exe"
	End If
	strExe = strExe & " " & Session("wk_ComCD")			'ﾛｸﾞｲﾝ仕入先CD
	strExe = strExe & ", " & Session.SessionID			'ｾｯｼｮﾝID
	strExe = strExe & ", " & apstrSysDateTime			'作成日時	
	strExe = strExe & ", " & Session("PROCID")			'ﾌﾟﾛｸﾞﾗﾑID
	strExe = strExe & ", " & Session("LogonID")			'ﾕｰｻﾞｰID
	strExe = strExe & ", " & Request("rdbDisp")			'表示条件①
	strExe = strExe & ", " & Request("chkGroup")		'表示条件②
	strExe = strExe & ", " & Request("rdbDate")			'日付指定
	strExe = strExe & ", " & Request("selYear") & "/" & Right(("0" & Request("selMonth")), 2) & "/" & Right(("0" & Request("selDay")), 2)
	strExe = strExe & ", " & Request("selEigyou")		'営業所
	strExe = strExe & ", " & Request("selRouteGp")		'配送ﾙｰﾄｸﾞﾙｰﾌﾟ
	strExe = strExe & ", " & Request("selRoute")		'配送ﾙｰﾄ
	strExe = strExe & ", " & Request("selShiwakeGp")	'仕分ｸﾞﾙｰﾌﾟ
	strExe = strExe & ", " & Request("selKigyou")		'企業名
	strExe = strExe & ", " & Request("selLocation")		'ロケーション選択
	strExe = strExe & ", " & Request("rdbLocation")		'ロケーション表示区分
	strExe = strExe & ", " & Request("chkPageShiwake")	'改ﾍﾟｰｼﾞ条件①
	strExe = strExe & ", " & Request("chkPageDisp")		'改ﾍﾟｰｼﾞ条件②
	strExe = strExe & ", " & ASPIT_TYPE					'接続DB
%>
<script language="JavaScript">
<!--
	//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ開く + VB処理開始
	csOpenStatusWin('<%=Session.SessionID%>','<%=apstrSysDateTime%>',<%=STATUS_UPD_PERSEC%>,'<%=strExe%>','<%=REFER_STYLESHEET%>');
 -->
</script>
<%
End Sub
%>

<%
Sub asReportHTML()
'************************************************************************
'*  関数名　　: Sub asReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/08 Ver 10.2.8　SVF化対応 by 大庭
'*			  : Rev 18.5.7 No.18_020  ルート別ピッキングリストの検索条件項目追加と帳票改修について(s-851) by 矢俣
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next

	xSql = ""
	xSql = xSql & "SELECT PL.*"
	xSql = xSql & "     , SUBSTRING(PL.日付,1,4) + '年' + SUBSTRING(PL.日付,6,2) + '月' + SUBSTRING(PL.日付,9,2) + '日' AS 日付表示"
	xSql = xSql & "     , (CONVERT(CHAR, PL.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD) + CONVERT(CHAR, PL.配送ﾙｰﾄCD)) AS ﾙｰﾄﾍｯﾀﾞCD"
	'改行用CDを作成
	Select Case Request.Cookies("gjr180radDisp")
		Case 1	'表示条件 - 店舗別
			xSql = xSql & " , CASE WHEN PL.仕分改ﾍﾟｰｼﾞ区分 = 0"
			xSql = xSql & "        THEN CASE WHEN PL.表示条件改ﾍﾟｰｼﾞ区分 = 0"
			xSql = xSql & "                  THEN '0'"
			xSql = xSql & "                  ELSE (CONVERT(CHAR, PL.企業CD) + CONVERT(CHAR, PL.店舗CD))"
			xSql = xSql & "              END"
			xSql = xSql & "        ELSE CASE WHEN PL.表示条件改ﾍﾟｰｼﾞ区分 = 0"
			xSql = xSql & "                  THEN (CONVERT(CHAR, PL.仕分ｸﾞﾙｰﾌﾟCD))"
			xSql = xSql & "                  ELSE (CONVERT(CHAR, PL.仕分ｸﾞﾙｰﾌﾟCD) + CONVERT(CHAR, PL.企業CD) + CONVERT(CHAR, PL.店舗CD))"
			xSql = xSql & "              END"
			xSql = xSql & "         END AS 改ページキー"
		Case 2	'表示条件 - 食材別
			xSql = xSql & " , CASE WHEN PL.仕分改ﾍﾟｰｼﾞ区分 = 0"
			xSql = xSql & "        THEN CASE WHEN PL.表示条件改ﾍﾟｰｼﾞ区分 = 0"
			xSql = xSql & "                  THEN '0'"
			xSql = xSql & "                  ELSE (CONVERT(CHAR, PL.大分類CD) + CONVERT(CHAR, PL.業者食材CD))"
			xSql = xSql & "              END"
			xSql = xSql & "        ELSE CASE WHEN PL.表示条件改ﾍﾟｰｼﾞ区分 = 0"
			xSql = xSql & "                  THEN (CONVERT(CHAR, PL.仕分ｸﾞﾙｰﾌﾟCD))"
			xSql = xSql & "                  ELSE (CONVERT(CHAR, PL.仕分ｸﾞﾙｰﾌﾟCD) + CONVERT(CHAR, PL.大分類CD) + CONVERT(CHAR, PL.業者食材CD))"
			xSql = xSql & "              END"
			xSql = xSql & "         END AS 改ページキー"
		Case 3	'表示条件 - 食材単位
			xSql = xSql & " , CASE WHEN PL.仕分改ﾍﾟｰｼﾞ区分 = 0"
			xSql = xSql & "        THEN 0"
			xSql = xSql & "        ELSE (CONVERT(CHAR, PL.仕分ｸﾞﾙｰﾌﾟCD))"
			xSql = xSql & "         END AS 改ページキー"
	End Select
	xSql = xSql & "  FROM SVJ_ﾙｰﾄ別ﾋﾟｯｷﾝｸﾞﾘｽﾄ PL"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_配送ﾙｰﾄﾊﾟﾀｰﾝ RP"
	xSql = xSql & "    ON PL.営業所CD  = RP.営業所CD"
	xSql = xSql & "   AND PL.企業CD    = RP.企業CD"
	xSql = xSql & "   AND PL.店舗CD    = RP.店舗CD"
	xSql = xSql & "   AND PL.配送ﾙｰﾄCD = RP.配送ﾙｰﾄCD"
	xSql = xSql & "   AND RP.仕入先CD  = " & Session("wk_ComCD")
	xSql = xSql & " WHERE PL.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND PL.作成日時  = '" & apstrSysDateTime & "'"
	'表示条件に合わせてOrder
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       PL.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "     , PL.配送ﾙｰﾄCD"
    xSql = xSql & "     , PL.仕分ｸﾞﾙｰﾌﾟCD"
    If Request.Cookies("gjr180radDisp") = 1 Then
        '表示条件が店舗別の場合、店舗、優先順位によるOrderを先に行う
        xSql = xSql & " , RP.優先順位"
        xSql = xSql & " , PL.企業CD"
        xSql = xSql & " , PL.店舗CD"
    End If
    If CStr(Request.Cookies("gjr180radLocation")) = "1" Then
		'①ロケーション区分がヘッダ表示の場合、棚番表示順によりORDER
		xSql = xSql & " , PL.棚番表示順"
        xSql = xSql & " , PL.棚番"
        If Request.Cookies("gjr180chkGroup") = "true" Then 
            '食材大分類別に表示の場合、食材CDによるOrderの前に大分類CDによりOrder
            xSql = xSql & " , PL.大分類CD"
        End If
    ElseIf Request.Cookies("gjr180radOutputOrder") = 2 Then
        '②出力順が「ﾛｹｰｼｮﾝ順」の場合、棚番表示順によりORDER
        If Request.Cookies("gjr180chkGroup") = "true" Then
            '食材大分類別に表示の場合、食材CDによるOrderの前に大分類CDによりOrder
            xSql = xSql & " , PL.大分類CD"
        End If  
	    xSql = xSql & " , PL.棚番表示順"
        xSql = xSql & " , PL.棚番"
    Else
        '①,②以外
        If Request.Cookies("gjr180chkGroup") = "true" Then
            '食材大分類別に表示の場合、食材CDによるOrderの前に大分類CDによりOrder
            xSql = xSql & " , PL.大分類CD"
        End If
    End If
    xSql = xSql & "     , PL.表示順"
    xSql = xSql & "     , PL.業者食材CD"
    If Request.Cookies("gjr180radDisp") <> 1 Then
        '表示条件が食材別の場合、店舗、優先順位によるOrderを後に行う
        xSql = xSql & " , RP.優先順位"
        xSql = xSql & " , PL.企業CD"
        xSql = xSql & " , PL.店舗CD"
    End If
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			Call asDisplayMsg(999)
			Exit Sub
			
		Case SQL_DATA_NONE
			Call asDisplayMsg(1)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(True, apstrSysDateTime)
			End If
			Exit Sub
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
    CONST X_CON_FUJIYA_SIIRESAKI_CODE = "286237"
	
	'レイアウトファイル名
	Select Case	Request.Cookies("gjr180radDisp")
		Case 1	'店舗別の場合
			If CStr(Request.Cookies("gjr180radLocation")) <> "2" Then
                If Session("wk_ComCD") = X_CON_FUJIYA_SIIRESAKI_CODE Then
                'ふじや対応 仕入先CDで使用する帳票を分岐
                    xobjSvf.pLayoutFileName = "gjr180_1_286237.xml"
                Else
				    xobjSvf.pLayoutFileName = "gjr180_1.xml"
                End If
			Else
				xobjSvf.pLayoutFileName = "gjr180_4.xml"
			End If
		Case 2	'食材別
			xobjSvf.pLayoutFileName = "gjr180_2.xml"
		Case 3	'食材単位
			If CStr(Request.Cookies("gjr180radLocation")) <> "2" Then
				xobjSvf.pLayoutFileName = "gjr180_3.xml"
			Else
                If Session("wk_ComCD") = X_CON_FUJIYA_SIIRESAKI_CODE Then
                'ふじや対応 仕入先CDで使用する帳票を分岐
                    xobjSvf.pLayoutFileName = "gjr180_5_286237.xml"
                Else
				    xobjSvf.pLayoutFileName = "gjr180_5.xml"
                End If
			End If
	End Select	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing


	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(True, apstrSysDateTime)
	End If
	
%>
<script language="javascript">
<!--
	CommandBtnEnable();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afFrmInfo();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

End Sub
%>

<%
Sub asDisplayMsg(vMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : vMsgCd : メッセージCD
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : 2009/02/18 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xMsg
	Select Case vMsgCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		Case 999
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
<script language="javascript">
<!--
	CommandBtnEnable();
-->
</script>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<center>
		<font color="red"><strong><%= xMsg%></strong></font>
		</center>
	</td>
</tr>
</table>
</body>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</html>
<%
End Sub
%>

