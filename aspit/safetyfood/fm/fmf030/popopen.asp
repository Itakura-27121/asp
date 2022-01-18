<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名  : popopen.asp
'*  機能概要    : 商品情報公開設定を行う
'*  備考        : 仕入先用機能
'*              : 2009/11/11 Rev 9.11.11 新規作成 by Seike
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>商品公開設定</title>
</head>
<%
	Dim apvalTblData()		'検索結果データ
	Dim apintRcdNum			'レコードナンバー
	Dim apintTotalData		'検索データ総数
	Dim apintResultFlg      '検索結果フラグ
	Dim apintIndex			'カウンタ
	Dim apStrSql        	'SQL文格納変数
	Dim aplngRecCnt			'処理件数

	if Request("hidPhase") = "1" then
	'★☆★☆登録処理☆★☆★
		call asDBTouroku
	else
	'★☆★☆HTML作成☆★☆★
		Call asHTML()
	end if

function afSetOpenShohin
'************************************************************************
'*  関数名　　: function afSetOpenShohin
'*  版数　　　: 001
'*  機能概要　: 商品情報公開設定を行う
'*  引数　　　: True or false
'*  戻り値　　: 無し
'*  備考　　　:
'*  　　　　　: 2009/11/11 Rev 9.11.11 新規作成 by Seike
'************************************************************************

on error resume next

Dim xKoukaiKigyoTbl	'公開対象企業テーブル

	afSetOpenShohin = false

	'■公開対象企業CSVデータを配列化■
	xKoukaiKigyoTbl = split(Request("chkOpenSet"),",")

	objConn.BeginTrans
	
	'★☆★☆　M_FDB公開商品設定　DELETE　☆★☆★
	apStrSql =				" DELETE M_FDB公開商品設定 "
	apStrSql = apStrSql &	" WHERE	 仕入先CD			= " & Session("WK_ComCD")
	apStrSql = apStrSql &	" AND	 業者CD				= " & Request("hidGyosyaCd")
	apStrSql = apStrSql &	" AND	 メーカーコード		= '" & Request("hidMakerCd") & "'"
	apStrSql = apStrSql &	" AND	 メーカープライベートコード = '" & Request("hidMakerPrivateCd") & "'"
	apStrSql = apStrSql &	" AND	 共通商品コード		= '" & Request("hidCommonItemCd") & "'"

	objConn.execute apStrSql,aplngRecCnt

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,apStrSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csOutputLogTxt(err.number, "afSetOpenShohin(popopen.asp):" & err.Description & "【SQL】" & apStrSql, "Error","fmf030")
		objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
		exit function
	End If

	'★☆★☆　M_FDB公開商品設定　INSERT　☆★☆★
	
	For apintIndex = 0 To ubound(xKoukaiKigyoTbl)
		apStrSql = ""
		apStrSql = apStrSql & " INSERT INTO M_FDB公開商品設定 "
		apStrSql = apStrSql & "("
		apStrSql = apStrSql & "	企業CD"
		apStrSql = apStrSql & ",仕入先CD"
		apStrSql = apStrSql & ",業者CD"
		apStrSql = apStrSql & ",メーカーコード"
		apStrSql = apStrSql & ",メーカープライベートコード"
		apStrSql = apStrSql & ",共通商品コード"
		apStrSql = apStrSql & ",品質非公開ﾌﾗｸﾞ"
		apStrSql = apStrSql & ",価格非公開ﾌﾗｸﾞ"
		apStrSql = apStrSql & ",ﾕｰｻﾞID"
		apStrSql = apStrSql & ",更新日付"
		apStrSql = apStrSql & ")"
		apStrSql = apStrSql & " SELECT distinct "
		apStrSql = apStrSql &		xKoukaiKigyoTbl(apintIndex)
		apStrSql = apStrSql & "," &	Session("WK_ComCD")
		apStrSql = apStrSql & "," &	Request("hidGyosyaCd")
		apStrSql = apStrSql & ",'" &	Request("hidMakerCd") & "'"
		apStrSql = apStrSql & ",'" &	Request("hidMakerPrivateCd") & "'"
		apStrSql = apStrSql & ",'" &	Request("hidCommonItemCd") & "'"
		apStrSql = apStrSql & "," &	Request("hidflgSecretHin")
		apStrSql = apStrSql & "," &	Request("hidflgSecretKak")
		apStrSql = apStrSql & ",'" & Session("LogonID") & "'"
		apStrSql = apStrSql & ",'" & cfSetDatetime & "'"
		objConn.execute apStrSql,aplngRecCnt
		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,apStrSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "afSetOpenShohin(popopen.asp):" & err.Description & "【SQL】" & apStrSql, "Error","fmf030")
			objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
			exit function
		End If
	next

	'★☆★☆　M_FDB公開商品　DELETE　☆★☆★
	'apStrSql =				" DELETE M_FDB公開商品 "
	'apStrSql = apStrSql &	" Where	 業者CD = " & Request("hidGyosyaCd")
	'apStrSql = apStrSql &	" AND	 メーカーコード = '" & Request("hidMakerCd") & "'"
	'apStrSql = apStrSql &	" AND	 メーカープライベートコード = '" & Request("hidMakerPrivateCd") & "'"
	'apStrSql = apStrSql &	" AND	 共通商品コード = '" & Request("hidCommonItemCd") & "'"
	'objConn.execute apStrSql, aplngRecCnt
	'If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
	'	Call csInsLog(0,apStrSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	'Else
		'ｴﾗｰﾛｸﾞ
	'	Call csOutputLogTxt(err.number, "afSetOpenShohin(popopen.asp):" & err.Description & "【SQL】" & apStrSql, "Error","fmf030")
	'	objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
	'	exit function
	'End If
	
	'★☆★☆　M_FDB公開商品　INSERT　☆★☆★
	'apStrSql = ""
	'◇◆◇◆　INSERT句　◆◇◆◇
	'apStrSql = apStrSql & " INSERT INTO M_FDB公開商品 "
	'apStrSql = apStrSql & " ( "
	'apStrSql = apStrSql & "	 企業CD "
	'apStrSql = apStrSql & "	,業者CD "
	'apStrSql = apStrSql & " ,メーカーコード "
	'apStrSql = apStrSql & " ,メーカープライベートコード "
	'apStrSql = apStrSql & " ,共通商品コード "
	'apStrSql = apStrSql & " ,品質非公開ﾌﾗｸﾞ "
	'apStrSql = apStrSql & " ,価格非公開ﾌﾗｸﾞ "
	'apStrSql = apStrSql & " ,ﾕｰｻﾞID "
	'apStrSql = apStrSql & " ,更新日付 "
	'apStrSql = apStrSql & " ) "
	'◇◆◇◆　SELECT句　◆◇◆◇
	'apStrSql = apStrSql & " SELECT distinct "
	'apStrSql = apStrSql & "  M_FDB公開商品設定.企業CD "
	'apStrSql = apStrSql & " ,M_FDB公開商品設定.業者CD "
	'apStrSql = apStrSql & " ,M_FDB公開商品設定.メーカーコード "
	'apStrSql = apStrSql & " ,M_FDB公開商品設定.メーカープライベートコード "
	'apStrSql = apStrSql & " ,M_FDB公開商品設定.共通商品コード "
	'□■企業内で公開(0)を優先する■□
	'apStrSql = apStrSql & " ,min(M_FDB公開商品設定.品質非公開ﾌﾗｸﾞ) "
	'apStrSql = apStrSql & " ,min(M_FDB公開商品設定.価格非公開ﾌﾗｸﾞ) "
	'apStrSql = apStrSql & " ,'" & Session("LogonID") & "'"
	'apStrSql = apStrSql & " ,'" & cfSetDatetime & "'"
	'◇◆◇◆　FROM句　◆◇◆◇
	'apStrSql = apStrSql & " FROM		M_FDBメーカー登録商品 "
	'apStrSql = apStrSql & " left join	M_FDB公開商品設定 "
	'apStrSql = apStrSql & " on			M_FDBメーカー登録商品.メーカーコード				=	M_FDB公開商品設定.メーカーコード "
	'apStrSql = apStrSql & " and			M_FDBメーカー登録商品.メーカープライベートコード	=	M_FDB公開商品設定.メーカープライベートコード "
	'apStrSql = apStrSql & " and			M_FDBメーカー登録商品.共通商品コード				=	M_FDB公開商品設定.共通商品コード "
	'◇◆◇◆　WHERE句　◆◇◆◇
	'apStrSql = apStrSql & " Where		M_FDB公開商品設定.業者CD = '" &	Request("hidGyosyaCd") & "'"
	'apStrSql = apStrSql & " AND			M_FDB公開商品設定.メーカーコード = '" &	Request("hidMakerCd") & "'"
	'apStrSql = apStrSql & "	AND			M_FDB公開商品設定.メーカープライベートコード = '" &	Request("hidMakerPrivateCd") & "'"
	'apStrSql = apStrSql & "	AND			M_FDB公開商品設定.共通商品コード = '" &	Request("hidCommonItemCd") & "'"
	'◇◆◇◆　GROUP BY句　◆◇◆◇
	'apStrSql = apStrSql & " group by "
	'apStrSql = apStrSql & " M_FDB公開商品設定.企業CD "
	'apStrSql = apStrSql & ",M_FDB公開商品設定.業者CD "
	'apStrSql = apStrSql & ",M_FDB公開商品設定.メーカーコード "
	'apStrSql = apStrSql & ",M_FDB公開商品設定.メーカープライベートコード "
	'apStrSql = apStrSql & ",M_FDB公開商品設定.共通商品コード "

	'objConn.execute apStrSql,aplngRecCnt

	'If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
	'	Call csInsLog(0,apStrSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	'Else
		'ｴﾗｰﾛｸﾞ
	'	Call csOutputLogTxt(err.number, "afSetOpenShohin(popopen.asp):" & err.Description & "【SQL】" & apStrSql, "Error","fmf030")
	'	objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
	'	exit function
	'End If
	
'★☆★☆　全更新終了　☆★☆★
	
	objConn.CommitTrans

	afSetOpenShohin = true

end function

Sub asDBTouroku
'************************************************************************
'*  関数名　　: Sub asDBTouroku
'*  版数　　　: 001
'*  機能概要　: DB登録を行う
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  　　　　　: 2009/11/11 Rev 9.11.11 新規作成 by Seike
'************************************************************************
	'■DB接続■
	if cfConnectDatabase = false then
		Call csOutputLogTxt(err.number, "main(meisai.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf030")
		call asKekkaHTML(99)
		exit Sub
	end if
	
	'■DB登録処理■
	if afSetOpenShohin() = true then
	'■成功■
		call asKekkaHTML(0)
	else
	'■失敗■
		call asKekkaHTML(99)
	end if
	
	'■DB接続解除■
	call cfCloseDatabase
	
end sub

Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asHTML()
'*  版数　　　: 001
'*  機能概要　: HTMLを作成する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  　　　　　: 2009/11/11 Rev 9.11.11 新規作成 by Seike
'************************************************************************
	'SQL文
	'■企業CD 0 全企業■
	apStrSql = " SELECT 0,'全企業',M_FDB公開商品設定.業者CD FROM M_企業 "
	apStrSql = apStrSql & " LEFT  JOIN M_FDB公開商品設定 ON M_FDB公開商品設定.企業CD = 0 "
	apStrSql = apStrSql & " AND M_FDB公開商品設定.仕入先CD = " & Session("WK_ComCD")
	apStrSql = apStrSql & " AND M_FDB公開商品設定.業者CD = " & Request("hidGyosyaCd")
	apStrSql = apStrSql & " AND M_FDB公開商品設定.メーカーコード = "& "'" &	Request("hidMakerCd") & "'"
	apStrSql = apStrSql & " AND M_FDB公開商品設定.メーカープライベートコード = "& "'" &	Request("hidMakerPrivateCd") & "'"
	apStrSql = apStrSql & " AND M_FDB公開商品設定.共通商品コード = " & "'" &	Request("hidCommonItemCd") & "'"
	apStrSql = apStrSql & " UNION "
	'■食の安心情報サービスを使用していて、関連がある企業■
	apStrSql = apStrSql & " SELECT M_企業.企業CD, M_企業.企業略称,M_FDB公開商品設定.業者CD FROM M_企業 "
	apStrSql = apStrSql & " INNER JOIN M_企業選択		 ON M_企業選択.企業CD = M_企業.企業CD "
	apStrSql = apStrSql & " INNER JOIN M_企業修正		 ON M_企業修正.企業CD = M_企業.企業CD "
	apStrSql = apStrSql & " LEFT  JOIN M_FDB公開商品設定 ON M_FDB公開商品設定.企業CD = M_企業.企業CD "
	apStrSql = apStrSql & " AND M_FDB公開商品設定.仕入先CD = " & Session("WK_ComCD")
	apStrSql = apStrSql & " AND M_FDB公開商品設定.業者CD = " & Request("hidGyosyaCd")
	apStrSql = apStrSql & " AND M_FDB公開商品設定.メーカーコード = "& "'" &	Request("hidMakerCd") & "'"
	apStrSql = apStrSql & " AND M_FDB公開商品設定.メーカープライベートコード = "& "'" &	Request("hidMakerPrivateCd") & "'"
	apStrSql = apStrSql & " AND M_FDB公開商品設定.共通商品コード = " & "'" &	Request("hidCommonItemCd") & "'"
	apStrSql = apStrSql & " WHERE M_企業.企業CD = M_企業選択.企業CD "
	apStrSql = apStrSql & " AND M_企業選択.仕入先CD = " & Session("wk_ComCD")
	apStrSql = apStrSql & " AND M_企業修正.食の安心情報サービス使用区分 = 1 "
	'検索開始レコード位置設定
	apintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	apintResultFlg = cfMkArraySearchData(apStrSql,apintTotalData,apvalTblData,true)

	select case apintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asKekkaHTML(1)
	case SQL_NG
	'DBエラー時の処理
		call asKekkaHTML(99)
		Call csOutputLogTxt(err.number, "asHTML(popopen.asp):" & err.Description & "【SQL】" & apStrSql, "Error","fmf030")
	case else
	'HTML文作成
		call asEditHTML
	end select
End Sub
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML()
'*  機能概要    : HTML作成
'*  引数        : 無し
'*  備考        :
'*              : 2009/11/11 Rev 9.11.11 新規作成 by Seike
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************

'■JavaScriptの書き出し■
call asEditJavaScript
Dim xChk	'□■Checkbox用変数■□

'★☆★☆HTML作成☆★☆★
%>
<body>
<form action="popopen.asp" method="POST" name="frmOpenSet" target="_self">
	<%'□■　タイトル部div　■□%>
	<div style="position:absolute; width: auto;left: 5px; top: 5px;">
	<table width="370px" align="center" border="0" cellspacing="1" cellpadding="1">
		<font style="font-size:25"><strong>||商品情報公開設定</strong></font>
	</table>
	<table width="370px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
			<tr><td colspan="2" align="center" class="tdHead">
				<font color="white">公開企業選択</font>&nbsp;&nbsp;&nbsp;&nbsp;
				<input type="button" value="全選択"		onclick="afAllCheckOn()"	style="width:70px;height:25px;background-color:tomato;color:white;" id=button1 name=button1>&nbsp;
				<input type="button" value="選択解除"	onclick="afAllCheckOff()"	style="width:70px;height:25px;background-color:tomato;color:white;" id=button3 name=button3>&nbsp;
			</td></tr>
	</table>
	</div>
	<%'□■　データ部div　■□%>
	<div style="overflow-y: auto; position:absolute; height:228px; width: auto;left: 5px; top: 66px;">
	<table width="370px" height="4px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black" style="table-layout: fixed">

		<%
		apintIndex = 0
		'★☆★☆企業ループ☆★☆★
		Do until apintIndex> ubound(apvalTblData,2) 
			if isnull(apvalTblData(2,apintIndex)) = false then
				xChk = "checked"
			else
				xChk = ""
			end if
		%>
			<tr class="tdData">
				<td width="25px" ><input type="checkbox" name="chkOpenSet" <%=xChk%> value="<%= cfSetSpace(apvalTblData(0,apintIndex)) %>" onclick="ajDataChange();"></td>
				<td width="330px"><%= cfSetSpace(apvalTblData(1,apintIndex)) %></td>
			</tr>
			<%
			apintIndex = apintIndex + 1
		Loop
		%>
		</table>
	</div>
	<%'□■　ボタン部div　■□%>
	<div style="position:absolute; width: auto;left: 5px; top: 305px;">
		<table width="370px" align="center" border="0" cellspacing="1" cellpadding="1" bordercolor="black">
			<tr height="50px">
				<td WIDTH="50%" align="center">
				<input type="button" value="設定"	style="width:70px;height:25px;background-color:tomato;color:white;"	onclick="if(confirm('設定します。よろしいですか？')==true){frmOpenSet.submit();}">
				</td>
				<td WIDTH="50%" align="center">
				<input type="button" value="閉じる" style="width:70px;height:25px;background-color:tomato;color:white;" onclick="if(frmOpenSet.hidDataChangeflg.value == 1){if(confirm('設定を完了せずに閉じてもよろしいですか？')==true){top.close();}}else{top.close();}">
				</td>
			</tr>
			<tr><td colspan ="2" align="center">
			”全企業”を選択すると、『食の安心情報サービス』に加入していて<br>
			貴社と取引設定のある全ての外食企業様に情報を公開できます。<br>
			<br>
			ＰＢ商品、留め型商品など、特定の相手先以外に<br>
			情報を公開したくない商品は、”全企業”にチェックを付けず<br>
			情報公開する外食企業様だけにチェックを付けてください。<br>
			</td></tr>
		</table>
	</div>
	<%'□■　div_end　■□%>
	<%'■フェーズ情報■%>
	<input type="hidden" name="hidPhase" value="1">
	<%'■　データ変更フラグ　■%>
	<input type="hidden" name="hidDataChangeflg" value="">
	<%'■商品情報■%>
	<input type="hidden" name="hidGyosyaCd"			value="<%=Request("hidGyosyaCd")%>">
	<input type="hidden" name="hidMakerCd"			value="<%=Request("hidMakerCd")%>">
	<input type="hidden" name="hidMakerPrivateCd"	value="<%=Request("hidMakerPrivateCd")%>">
	<input type="hidden" name="hidCommonItemCd"		value="<%=Request("hidCommonItemCd")%>">
	<input type="hidden" name="hidflgSecretHin" value="<%=Request("hidflgSecretHin")%>">
	<input type="hidden" name="hidflgSecretKak"	value="<%=Request("hidflgSecretKak")%>">
</form>
</body>
</html>
<%
end sub
%>

<%
Sub asKekkaHTML(rMsgNumber)
'************************************************************************
'*  関数名　　: Sub asKekkaHTML()
'*  版数　　　: 001
'*  機能概要　: 完了用HTNL
'*  引数　　　: ByRef : rMsgNumber
'*  戻り値　　: 無し
'*  備考　　　:
'*  　　　　　: 2009/11/11 Rev 9.11.11 新規作成 by Seike
'************************************************************************
	Dim xMsg
	Select case rMsgNumber
	case 0
		xMsg = "<br>　　　　設定が完了しました。"
	case 1
		xMsg = "<br>企業データを取得できませんでした"
	case 99
		xMsg = "　　　　　データベースエラー<br>(管理者に問い合わせてください)"
	end select
	
	'HTML作成
	%>
	<body>
	<center>
	<table height="100%" width="220px" align="center" border="0" cellspacing="1" cellpadding="1">
	<tr valign="bottom"><td colspan="2"><strong><font color="red"><%=xMsg%></font></strong>
	</td></tr>
	<tr valign="top"><td width="30px" >&nbsp;</td><td><input type="button" value="閉じる" style="width:70px;height:25px;background-color:tomato;color:white;" onclick="top.close()">
	</td></tr>
	<p>
	</center>
	</body>
	</html>
<%
end sub
%>
<%
Sub asEditJavaScript
'************************************************************************
'*  関数名　　: 
'*  版数　　　: 001
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  　　　　　: 2009/11/11 Rev 9.11.11 新規作成 by Seike
'************************************************************************
%>
<script language="JavaScript">
<!--
	history.forward();

//■全選択■
function afAllCheckOn(){
<%If ubound(apvalTblData,2)  = 0 Then %>
		frmOpenSet.chkOpenSet.checked=true;
		ajDataChange();
		return true;
<% Else %>
	<%For apintIndex = 0 To ubound(apvalTblData,2)  %>
		frmOpenSet.chkOpenSet[<%=apintIndex%>].checked=true;
	<%Next %>
	ajDataChange();
	return true;
<%End If %>
}
//■全解除■
function afAllCheckOff(){
<%If ubound(apvalTblData,2)  = 0 Then %>
		frmOpenSet.chkOpenSet.checked=false;
		ajDataChange();
		return true;
<% Else %>
	<%For apintIndex = 0 To ubound(apvalTblData,2)  %>
		frmOpenSet.chkOpenSet[<%=apintIndex%>].checked=false;
	<%Next %>
	ajDataChange();
	return true;
<%End If %>
}
//□■　データ変更判断　■□
function ajDataChange(){
frmOpenSet.hidDataChangeflg.value = 1
}
//-->
</script>
<%
End Sub
%>