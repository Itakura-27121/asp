<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : batch.asp
'*  機能概要    : 処理状況を表示
'*  備考        :
'*  更新履歴    : Rev 11.6.30 新規作成 by oisi
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
	'■定数宣言
	Const P_CON_INTERVAL = 5
	Const P_CON_BUTSURYU_KIGYO_CODE      = "92005000"
    Const P_CON_BUTSURYU_SHIIRESAKI_CODE = "11101692"
	
	'■変数宣言
	Dim apintTemp
	Dim apstrTemp()
	Dim apintpercent		'処理進行率(%)
	Dim apstrCreateDate		'作成日時
	Dim apintMsgCd
	Dim apstrSysDate
	Dim apstrDefDate
	Dim apstrButsuryuTbl()
	Dim apintButsuryuCnt
	Dim wshShell			'オブジェクト
	
	'主処理
	Call asMain
	
%>

<%		
Sub asMain()
%>
<html>
<head>
<title></title>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script Language="JavaScript">
<!--

//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

var subWin;
window.onload=function() {
	if ($("#phase").val()=="0") {
		//食材･日付をdisabled
		asjChangeJoken(0);
		afGetYoubi();
	}
	if ($("#phase").val()=="3") {
		//食材･日付をdisabled
		if ($("#hidShokuzaiCd").val()=="") {
			$("input[name=rdoJoken]")[0].checked = true;
			asjChangeJoken(0);
			afGetYoubi();
		} else {
			$("input[name=rdoJoken]")[1].checked = true;
			$("#txtShokuzai").html("");
			$("#txtShokuzai").html('<%=Request("hidShokuzaiName")%>');
			asjChangeJoken(1);
			afGetYoubi();
		}
	}
	self.window.focus();
}
window.onunload=function() {
	asWindowClose();
}
function asjChangeJoken(jValue) {
	if (jValue==0) {
		$(".target_disabled").attr("disabled", true);
		$(".target_disabled").addClass("txtDisabled");
		$("#txtShokuzai").html("");
		$("#hidShokuzaiCd").val("");
		$("#hidShokuzaiName").val("");
		afGetYoubi();
		$("#calShitei").hide();
		$("#calShitei_disabled").show();
	} else {
		$(".target_disabled").removeAttr("disabled");
		$(".target_disabled").removeClass("txtDisabled");
		$("#calShitei").show();
		$("#calShitei_disabled").hide();
	}
	asWindowClose();
}
function asjRunBatch() {
	if ($("#rdoJoken1").attr("checked")==true) {
		//食材選択チェック
		if ($("#hidShokuzaiCd").val()=="") {
			alert("食材を選択してください");
			return false;
		}
		//日付チェック
		if (afShoribiChk()==false){return false}
		if($("#selYear").val() + "/" + $("#selMonth").val() + "/" + $("#selDate").val() < $("#hid3MonthMae").val()) {
			alert("指定日付は当日の過去3ヶ月から当日まで指定可能です");
			$("#selYear").focus();
			return false;
		}
		if($("#selYear").val() + "/" + $("#selMonth").val() + "/" + $("#selDate").val() > $("#hidSysDate").val()) {
			alert("指定日付は当日の過去3ヶ月から当日まで指定可能です");
			$("#selYear").focus();
			return false;
		}
	}
	asWindowClose();
	$("#phase").val(1);
	frmBatch.submit();
}
function asjReturn() {
	$("#phase").val("3");
	frmBatch.submit();
}
//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmBatch.selYear", _
					"document.frmBatch.selMonth", _
					"document.frmBatch.selDate","selYoubi" %>
	return true;
}
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
//企業食材検索ｳｨﾝﾄﾞｳオープン
function csOpenSyokuzaiSubWin(){
	asWindowClose();
	var url
	url = 'syokuzai_search/syokuzai_serch.asp'
	url = url + '?hidButsuCenCd=' + Number(frmBatch.selButsuryu.value.substr(16,4));
	url = url + '&hidButsuCenShiireCd=' + Number(frmBatch.selButsuryu.value.substr(8,8));
	url = url + '&hidBCd=' + Number(frmBatch.selButsuryu.value.substr(8,12));

	var option

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
	subWin.focus();
}
function afShoribiChk()
{
	<% csChkDate "frmBatch.selYear", "frmBatch.selMonth", "frmBatch.selDate" %>
	return true;
}
function asjChangeButsuryu () {
	//$("#txtShokuzai").html("");
	//$("#hidShokuzaiCd").val("");
	asWindowClose();
}

//-->
</script>
</head>
<body>

<%
	'引数セット
	apstrCreateDate = Trim(CStr(Request.QueryString("date")))
	If apstrCreateDate = "" Then
		apstrCreateDate = cfSetDatetime()
	End If
	apstrSysDate     = cfSetDatetime()
	apstrDefDate     = Request("selYear") & "/" & Request("selMonth") & "/" & Request("selDate")
	If apstrDefDate  = "//" Then
		apstrDefDate = apstrSysDate
	End If
	apintMsgCd = ""
	
	'フェーズ別処理
	Select Case Trim(CStr(Request("phase")))
		Case "", "0", "3"
			If afGetButsuryuCenter() Then
				'検索画面表示
				Call asMakeHtml_Kensaku()
			End If
			
		Case "1"
			'食材チェック
			If afChkShokuzaiCd Then
				'実行中チェック
				If afChkRunningBatch Then
					Call asStartShori()
					Call afExecuteBatch()
					Call asMakeHtml_Processing(0)
				End If
			End If
			
		Case "2"
			'バッチの進捗をチェック
			If afChkBatchStatus Then
				Call asMakeHtml_Processing(apstrTemp(0,0))
			End If

	End Select
	
	'メッセージがあれば表示/中断
	If apintMsgCd <> "" Then
		Call asMakeHtml_Msg()
	End If
	
%>
</body>
</html>
<%
End Sub
%>

<%
Function afChkShokuzaiCd()
'************************************************************************
'*  関数名　　　: function afChkShokuzaiCd()
'*  機能概要　　: バッチ実行
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴	: Rev 11.6.30 新規作成 by oisi
'************************************************************************
	Dim xSql

	afChkShokuzaiCd = False
	
	If Request("hidShokuzaiCd") <> "" Then
		xSql = ""
		xSql = xSql & "SELECT M_業者企業食材.企業食材CD"
		xSql = xSql & "     , M_業者企業食材.企業食材名称"
		xSql = xSql & "     , M_業者企業食材.業者食材CD"
		xSql = xSql & "     , M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD"
		xSql = xSql & "     , M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD"
		xSql = xSql & "     , M_業者企業食材.規格"
		xSql = xSql & "  FROM M_物流ｾﾝﾀｰ取扱商品"
		xSql = xSql & "	 LEFT JOIN "
		xSql = xSql & "		  (SELECT M_業者企業食材.業者CD "
		xSql = xSql & "              , M_業者企業食材.企業CD "
		xSql = xSql & "              , M_業者企業食材.企業食材CD "
		xSql = xSql & "              , M_業者企業食材.業者食材CD "
		xSql = xSql & "              , M_企業食材.企業食材名称 "
		xSql = xSql & "              , M_業者企業食材.規格 "
		xSql = xSql & "              , M_業者企業食材.単価単位 "
		xSql = xSql & "              , M_業者企業食材.発注単位 "
		xSql = xSql & "              , M_業者企業食材.大分類CD "
		xSql = xSql & "              , M_業者企業食材.取扱開始日 "
		xSql = xSql & "              , M_業者企業食材.取扱終了日 "
		xSql = xSql & "           FROM M_企業食材 "
		xSql = xSql & "          INNER JOIN "
		xSql = xSql & "                M_業者企業食材 "
		xSql = xSql & "             ON M_企業食材.企業CD=M_業者企業食材.企業CD "
		xSql = xSql & "            AND M_企業食材.企業食材CD=M_業者企業食材.企業食材CD "
		xSql = xSql & "            AND M_企業食材.旧食材ID=M_業者企業食材.食材ID "
		xSql = xSql & "       ) M_業者企業食材 "
		xSql = xSql & "    ON M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = M_業者企業食材.業者CD "
		xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.企業CD = M_業者企業食材.企業CD "
		xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = M_業者企業食材.企業食材CD "
		xSql = xSql & " WHERE RIGHT('00000000' + CONVERT(VARCHAR,M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD),8) "
		xSql = xSql & "       + RIGHT('0000' + CONVERT(VARCHAR,M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD),4) = '" & Right(Request("selButsuryu"),12) & "' "
		xSql = xSql & "   AND M_業者企業食材.企業食材CD = '" & Request("hidShokuzaiCd") & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, apintTemp, apstrTemp, True)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "asMain(batch.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				apintMsgCd = 1001
				Exit Function
			Case SQL_DATA_NONE
				apintMsgCd = 11
				Exit Function
		End Select
	End If
	
	'正常終了
	afChkShokuzaiCd = True
	
End Function
%>

<%
Function afExecuteBatch()
'************************************************************************
'*  関数名      : Function afExecuteBatch
'*  機能概要    : バッチ実行
'*  引数        : 無し
'*  戻り値      : 常時True
'*  備考        :
'*  更新履歴    : Rev 11.6.30 新規作成 by oisi
'*              : Rev 15.12.4  No.15_054 イートアンド様向け発注支援 GGP390.exeのパスを修正 by 吉村
'************************************************************************
	Dim xstrArgument

	afExecuteBatch = False
	
	'引数作成
	xstrArgument = ""
	'企業CD+物流ｾﾝﾀｰ仕入先CD+物流ｾﾝﾀｰCD
	xstrArgument = xstrArgument & Request("selButsuryu")
	If CStr(Request("rdoJoken")) = "1" Then
		xstrArgument = xstrArgument & Right(Space(13) & Request("hidShokuzaiCd"),13)
		xstrArgument = xstrArgument & Request("selYear") & Request("selMonth") & Request("selDate")
	End If
	xstrArgument = """" & Right(Space(20) & Session.SessionID,20) & apstrCreateDate & """ """ & xstrArgument & """"
	
	'exeの実行
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "\BATCH\GGP390\GGP390.exe" & " " & xstrArgument
	Set wshShell = Nothing
	
	afExecuteBatch = True
	
End Function
%>

<%
Function asStartShori()
'************************************************************************
'*  関数名　　　: function asStartShori()
'*  機能概要　　: バッチ進捗チェック
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴	: Rev 11.6.30 新規作成 by oisi
'************************************************************************
	Dim xSql

On Error Resume Next

	asStartShori = False
	
	'DB接続
	If Not cfConnectDatabase() Then
		apintMsgCd = SQL_NG
		Exit Function
	End If
	
	'処理状況ワークにデータ登録(DELETE - INSERT)
	xSql = ""
	xSql = xSql & "DELETE FROM W_処理状況"
	xSql = xSql & " WHERE SESSIONID = '"  & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
	'SQL実行
	objconn.commandTimeOut=60
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number,"asStartShori(batch.asp):" & Err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		apintMsgCd = SQL_NG
		'DB接続解除
		Call cfCloseDatabase
		Exit Function
	End If
	xSql = ""
	xSql = xSql & "INSERT W_処理状況"
	xSql = xSql & "     ( 処理率"
	xSql = xSql & "     , SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & ") VALUES ("
	xSql = xSql & "       0"
	xSql = xSql & "     , '"  & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrCreateDate & "'"
	xSql = xSql & ")"
	'SQL実行
	objconn.commandTimeOut=60
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number,"asStartShori(batch.asp):" & Err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		apintMsgCd = SQL_NG
		'DB接続解除
		Call cfCloseDatabase
		Exit Function
	End If

	'DB接続解除
	Call cfCloseDatabase
	
	'正常終了
	asStartShori = True
	
End Function
%>

<%
Function afChkBatchStatus()
'************************************************************************
'*  関数名　　　: function afChkBatchStatus()
'*  機能概要　　: バッチ進捗チェック
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴	: Rev 11.6.30 新規作成 by oisi
'************************************************************************
	Dim xSql

	afChkBatchStatus = False
	
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT 処理率"
	xSql = xSql & "  FROM W_処理状況 "
	xSql = xSql & " WHERE SESSIONID = '"  & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintTemp, apstrTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afChkBatchStatus(batch.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintMsgCd = 1001
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call csOutputLogTxt(err.number, "afChkBatchStatus(batch.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintMsgCd = 3001
			Exit Function
		Case SQL_SUCCESS
			'処理進行率(%)
			If CLng(apstrTemp(0,0)) >= CLng(100) Then
				apintMsgCd = apstrTemp(0,0)
				Exit Function
			End If
	End Select
	
	'正常終了
	afChkBatchStatus = True
	
End Function
%>

<%
Function afChkRunningBatch()
'************************************************************************
'*  関数名　　　: function afChkRunningBatch()
'*  機能概要　　: バッチ処理中チェック
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴	: Rev 11.6.30 新規作成 by oisi
'************************************************************************
	Dim xSql

	afChkRunningBatch = False
	
	'SQL文	
	xSql = ""
	xSql = xSql & "SELECT ﾊﾞｯﾁ起動日時"
	xSql = xSql & "     , ﾊﾞｯﾁ終了日時"
	xSql = xSql & "  FROM M_物流ｾﾝﾀｰ "
	xSql = xSql & " WHERE RIGHT('00000000' + CONVERT(VARCHAR,仕入先CD),8) "
	xSql = xSql & "       + RIGHT('0000' + CONVERT(VARCHAR,物流ｾﾝﾀｰCD),4) = '" & Right(Request("selButsuryu"),12) & "'"
	xSql = xSql & "   AND IsNull( ﾊﾞｯﾁ起動日時 , '' ) <> '' "
	xSql = xSql & "   AND IsNull( ﾊﾞｯﾁ終了日時 , '' ) = '' "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintTemp, apstrTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asMain(batch.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			apintMsgCd = 1001
			Exit Function
		Case SQL_SUCCESS
			apintMsgCd = 10
			Exit Function
	End Select
	
	'正常終了
	afChkRunningBatch = True

End Function
%>

<%
Function afGetButsuryuCenter()
'************************************************************************
'*  関数名　　　: function afGetButsuryuCenter()
'*  機能概要　　: 検索条件の物流センターﾃﾞｰﾀ取得
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴	: Rev 11.6.30 新規作成 by oisi
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
	Dim xSql

	afGetButsuryuCenter = False
	
	'物流センターﾏｽﾀからﾃﾞｰﾀ取得
	xSql = ""
    If CStr(Session("wk_ComType")) = CStr(CON_SIIRE) Then
        If Cstr(Session("wk_ComCd")) = P_CON_BUTSURYU_SHIIRESAKI_CODE Then
            xSql = xSql & "SELECT Right('00000000' + Convert(varchar," & P_CON_BUTSURYU_KIGYO_CODE & "),8) "
        Else
            xSql = xSql & "SELECT Right('00000000' + Convert(varchar,MIN(M_物流ｾﾝﾀｰ営業所店舗関連.企業CD)),8) "
        End If
 	Else
 		xSql = xSql & "SELECT Right('00000000' + Convert(varchar," & CStr(Session("wk_ComCd")) & "),8) "
	End If
	xSql = xSql & "	      + Right('00000000' + Convert(varchar,M_物流ｾﾝﾀｰ.仕入先CD),8) "
	xSql = xSql & "	      + Right('0000' + Convert(varchar,M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD),4) AS 物流ｾﾝﾀｰCD "
	xSql = xSql & "		, M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 "
	xSql = xSql & "  FROM M_物流ｾﾝﾀｰ営業所店舗関連 "
	xSql = xSql & "	 LEFT JOIN"
	xSql = xSql & "       M_物流ｾﾝﾀｰ"
	xSql = xSql & "    ON M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD "
	xSql = xSql & "   AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD "
	If CStr(Session("wk_ComType")) = CStr(CON_SIIRE) Then
		xSql = xSql & " WHERE M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = " & CStr(Session("wk_ComCd"))
 	Else
 		If CStr(Session("wk_ComCD")) = P_CON_BUTSURYU_KIGYO_CODE Then
 			xSql = xSql & " WHERE M_物流ｾﾝﾀｰ営業所店舗関連.企業CD IN (SELECT DISTINCT 新企業CD "
 			xSql = xSql & "                                             FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
 			xSql = xSql & "                                          ) "
 		Else
 			xSql = xSql & " WHERE M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = " & CStr(Session("wk_ComCd"))
 		End If
	End If
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD"
	xSql = xSql & "     , M_物流ｾﾝﾀｰ.仕入先CD"
	xSql = xSql & "     , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD"
	xSql = xSql & "     , M_物流ｾﾝﾀｰ.仕入先CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,apintButsuryuCnt,apstrButsuryuTbl,True)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number,"afGetButsuryuCenter(batch.asp):" & Err.Description & "【SQL】" & xSql,"Error",Session("PROCID"))
			apintMsgCd = 1001
			Exit Function
		Case SQL_DATA_NONE
			apintMsgCd = 2001
			Exit Function
	End Select
	
	'正常終了
	afGetButsuryuCenter = True

End Function
%>

<%
Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名      : asMakeHtml_Kensaku()
'*  機能概要    : 検索画面HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.6.30 新規作成 by oisi
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xIdx
%>

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="z-index:3;position:absolute; top:0px; left:0px; background-color:white; width:350px; display:none;">
</div>

<div id="divBatch" style="width: 700px; margin: 0 auto;">
	<form action="batch.asp" method="post" name="frmBatch" onsubmit="return false" target="_self">
		<label style="font-size:100%;font-weight:bold;">■在庫反映条件指定</label>
		<!--検索条件ヘッダ-->
		<table ALIGN="center" WIDTH="700px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<colgroup>
			<col width="110px">
			<col width="490px">
			<col width="100px">
		</colgroup>
		<%'物流センター名%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">物流センター名&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</font></td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" colspan="1">
				<select name="selButsuryu" style="WIDTH: 100%" onchange="asjChangeButsuryu();">
					<%call csMakeList(apstrButsuryuTbl,0,1,Request("selButsuryu"),false,apintButsuryuCnt)%>
				</select>
			</td>
			<td nowrap align="center" bgcolor="<% = GG_TABLE_FIELD %>">
				<input type="button" value="入力リセット" alt="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" onclick="reset();asjChangeJoken(0);">
			</td>
		</tr>
		<%'条件指定%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" rowspan="1">
				<font color="white">条件指定</font>
			</td>
			<td HEIGHT="23px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<input type="radio" id="rdoJoken0" name="rdoJoken" value="0" onclick="asjChangeJoken(this.value);" checked>
					<label for="rdoJoken0">指定なし</label>
				</input>
				<input type="radio" id="rdoJoken1" name="rdoJoken" value="1" onclick="asjChangeJoken(this.value);">
					<label for="rdoJoken1">食材・日付指定</label>
				</input>
			</td>
		</tr>
		<%'指定食材%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">指定食材</font></td>
			<td id="txtShokuzai" name="txtShokuzai" bgcolor="<% = GG_TABLE_FIELD %>" colspan="1" text="<%=request("hidShokuzaiName")%>">
			</td>
			<td nowrap align="center" bgcolor="<% = GG_TABLE_FIELD %>">
				<input type="button" class="target_disabled" value="食材検索" alt="食材検索" style="WIDTH: 100px" id="btnSearchShokuzai" name="btnSearchShokuzai" onclick="csOpenSyokuzaiSubWin();">
			</td>
		</tr>
		<%'指定日付%>
		<tr HEIGHT="23px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">指定日付</font>
			</td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<select id="selYear" name="selYear" class="target_disabled" onchange="afGetYoubi();">
				<%For xIdx = 0 To 1%>
					<option <%If CStr(Clng(Left(apstrSysDate,4))+xIdx-1)=Left(apstrDefDate,4) Then Response.Write "selected"%>
						value="<%=CStr(Clng(Left(apstrSysDate,4))+xIdx-1)%>"><%=CStr(Clng(Left(apstrSysDate,4))+xIdx-1)%></option>
				<%Next%>
				</select>年
				<select id="selMonth" name="selMonth" class="target_disabled" onchange="afGetYoubi();">
				<%For xIdx = 1 To 12%>
					<option <%If Right("0" & CStr(xIdx),2)=Mid(apstrDefDate,6,2) Then Response.Write "selected"%>
						value="<%=Right("0" & CStr(xIdx),2)%>"><%=xIdx%></option>
				<%Next%>
				</select>月
				<select id="selDate" name="selDate" class="target_disabled" onchange="afGetYoubi();">
				<%For xIdx = 1 To 31%>
					<option <%If Right("0" & CStr(xIdx),2)=Mid(apstrDefDate,9,2) Then Response.Write "selected"%>
						value="<%=Right("0" & CStr(xIdx),2)%>"><%=xIdx%></option>
				<%Next%>
				</select>日
				<label nowrap bgcolor="<% = GG_TABLE_FIELD %>" id="selYoubi" name="selYoubi" style="width:2em;">　</label>
				<img src="../images/calender.gif" id="calShitei" valign="middle" class="point imgCalender target_disabled" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14" style="cursor:pointer;"
				 onclick="csSetCalender('selYear','selMonth','selDate','指定日付',null,afGetYoubi,'<%=Clng(Left(apstrSysDate,4))-1%>','<%=Clng(Left(apstrSysDate,4))%>',0,200);">
				<img src="../images/calender_disabled.gif" id="calShitei_disabled" valign="middle" class="imgCalender" WIDTH="15" HEIGHT="14" style="cursor:default;">
				<label valign="middle">以降のデータ</label>
			</td>
		</tr>
		</table>
		<div style="margin:10px 0 0 0; text-align: center;">
			<input type="button" value="在庫反映" alt="在庫反映" style="WIDTH: 100px;" id="btnRunBatch" name="btnRunBatch" onclick="asjRunBatch();">
		</div>
		<input type="hidden" id="phase"           name="phase"           value="<%=Request("phase")%>">
		<input type="hidden" id="hidShokuzaiCd"   name="hidShokuzaiCd"   value="<%=Request("hidShokuzaiCd")%>">
		<input type="hidden" id="hidShokuzaiName" name="hidShokuzaiName" value="<%=Request("hidShokuzaiName")%>">
		<input type="hidden" id="hid3MonthMae"    name="hid3MonthMae"    value="<%=DateAdd("m",-3,apstrSysDate)%>">
		<input type="hidden" id="hidSysDate"      name="hidSysDate"      value="<%=apstrSysDate%>">
	</form>
</div>
<%
End Sub
%>

<%
Sub asMakeHtml_Processing(apintPercent)
'************************************************************************
'*  関数名      : asMakeHtml_Processing()
'*  機能概要    : 処理中HTML文作成
'*  引数        : apintPercent:処理率
'*  備考        :
'*  更新履歴	: Rev 11.6.30 新規作成 by oisi
'************************************************************************
%>
<meta HTTP-EQUIV="Refresh" 
      CONTENT="<%=P_CON_INTERVAL%>;URL=batch.asp?phase=2&date=<%=apstrCreateDate%>&hidShokuzaiCd=<%=Request("hidShokuzaiCd")%>&hidShokuzaiName=<%=Request("hidShokuzaiName")%>&selYear=<%=Request("selYear")%>&selMonth=<%=Request("selMonth")%>&selDate=<%=Request("selDate")%>&selButsuryu=<%=Request("selButsuryu")%>">

<table width="100%" height="100%" border="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td>
		<table align="center" valign="center" width="350px" border="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td>
				<marquee scrollamount="6">
					<font color="red"><b>在庫データ反映中です。しばらくお待ちください。</b></font>
				</marquee>
			</td>
		<tr>
		<tr>
			<td>
				<table style="width:100%; border: 1px solid black;" CELLSPACING="0" CELLPADDING="0">
				<tr>
					<td>
						<table width="350px" height="30px" CELLSPACING="0" CELLPADDING="0">
						<tr height="100%">
							<%If CStr(apintPercent)="0" Then%>
							<td width="*" align="center" bgcolor="dcdcdc">
								<font color="000000">0%</font>
							</td>
							<%ElseIf CLng(apintPercent) >= 100 Then%>
							<td width="*" align="center" bgcolor="dcdcdc">
								<font color="ffffff">Complete!</font>
							</td>
							<%Else%>
							<td width="<%=apintpercent%>%" bgcolor="ff6699" align="center">
								<font color="ffffff"><%=apintPercent%>%</font>
							</td>
							<td width="*" align="center" bgcolor="dcdcdc">&nbsp</td>
							<%End If%>
						</tr>
						</table>
					</td>
				</tr>
				</table>
			</td>
		<tr>
		</table>
	</td>
</tr>
</table>
<%
End Sub
%>

<%
Sub asMakeHtml_Msg()
'************************************************************************
'*  関数名      : asMakeHtml_Msg()
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴	: Rev 11.6.30 新規作成 by oisi
'************************************************************************
Dim apstrMsg

	Select Case CStr(apintMsgCd)
	Case "10"
		apstrMsg = "他ユーザまたは定期バッチにより在庫計算処理中です。時間をおいて再度実行してください。"
	Case "11"
		apstrMsg = "指定された食材が取扱商品マスタに存在しません。"
	Case "100"
		apstrMsg = "在庫データ反映処理が正常に終了しました。"
	Case "999"
		apstrMsg = "在庫データ反映処理に失敗しました。"
	Case else
		If CLng(apintMsgCd) >= 100 And CLng(apintMsgCd) < 999 Then
			apstrMsg = "在庫データ反映処理が正常に終了しました。"
		ElseIf CLng(apintMsgCd) >= 1000 And CLng(apintMsgCd) < 2000 Then
			apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
		ElseIf CLng(apintMsgCd) >= 2000 And CLng(apintMsgCd) < 3000 Then
			apstrMsg = "物流センターマスタに必要なデータがありません。"
		ElseIf CLng(apintMsgCd) >= 3000 And CLng(apintMsgCd) < 4000 Then
			apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		Else
			apstrMsg = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		End If
	End Select

%>
<form action="batch.asp" method="post" name="frmBatch" onsubmit="return false" target="_self">
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font>
		</td>
	</tr>
	<tr align="center" style="margin:10px;">
		<td NOWRAP ALIGN="center">
			<input type="button" value="戻る" alt="戻る" style="WIDTH: 100px;" id="btnReturn" name="btnReturn" onclick="asjReturn();">
		</td>
	</tr>
</table>
<input type="hidden" id="phase" name="phase">
<input type="hidden" id="selButsuryu" name="selButsuryu" value="<%=Request("selButsuryu")%>">
<input type="hidden" id="hidShokuzaiCd" name="hidShokuzaiCd" value="<%=Request("hidShokuzaiCd")%>">
<input type="hidden" id="hidShokuzaiName" name="hidShokuzaiName" value="<%=Request("hidShokuzaiName")%>">
<input type="hidden" id="selYear" name="selYear" value="<%=Request("selYear")%>">
<input type="hidden" id="selMonth" name="selMonth" value="<%=Request("selMonth")%>">
<input type="hidden" id="selDate" name="selDate" value="<%=Request("selDate")%>">
</form>
<%
End Sub
%>
