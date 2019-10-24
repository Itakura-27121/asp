<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件,仕入先一覧表表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/04/25 Ver 001 新規作成  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<%
	Dim apstrShiiresakiTbl()	'仕入先格納配列
	Dim aplngShiiresakiCnt		'仕入先データ数
	Dim aplngRecNum				'先頭データナンバー
	Dim apstrResult				'検索結果
	Dim apSelShiireCd			'企業CD
	Dim aplngUserCd				'ユーザID
	Dim apstrShiireCdFrom
	Dim apstrShiireCdTo
	Dim apstrShiireKana
	Dim apintSentaku
	
	'メイン
	call asMain
	
Sub asMain()

Dim apstrPhase

	'セッションチェック
	if not cfSessionChk then exit sub

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asMain(meisai.asp):ﾃﾞｰﾀﾍﾞｰｽ接続失敗", "Error","gmfe30")
		call asDisplayMsg(99)
		exit sub
	end if
	
	apstrShiireCdFrom = Request("hidShiireCdFrom")
	apstrShiireCdTo = Request("hidShiireCdTo")
	apstrShiireKana = Request("hidShiireKana")
	apstrPhase = Request("hidPhase")					'フェイズ設定
	apSelShiireCd = Request("hidShiireCd")				'仕入先CD
	aplngUserCd = Session("LogonID")					'ユーザID
	apintSentaku = Request("radSentaku")				'選択分/未選択分/全部
	
	select Case apstrPhase
	Case 0
	'仕入先表示
		call asGetData
	Case 1
	'更新終了
		if (afUpdData) then
			call asDispHtml(1)
		end if
	Case 2
	'更新して次のページを表示
		if (afUpdData) then
			call asGetData
		end if
	End select

	call cfCloseDatabase

End sub
%>

<%
Sub asGetData()
'************************************************************************
'*  関数名　　: Sub asGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/04/25 Ver 001 新規作成  by 山村
'************************************************************************
Dim xWhere

	aplngRecNum = Request("hidRecNum")
	
	'SQL文作成
	xStr = " SELECT M_仕入先.仕入先CD,仕入先略称"
	xStr = xStr & ",CASE WHEN TBL_選択.関連仕入先CD Is Null THEN '' ELSE 'checked' END"
	xStr = xStr & ",CASE WHEN 設定件数>0 THEN '有' ELSE '　' END"
	xStr = xStr & " FROM M_仕入先 "
	xStr = xStr & " LEFT JOIN (SELECT 関連仕入先CD FROM M_関連仕入先 WHERE 仕入先CD=" & apSelShiireCd & ") TBL_選択"
	xStr = xStr & "   ON M_仕入先.仕入先CD=TBL_選択.関連仕入先CD" 
	xStr = xStr & " LEFT JOIN (SELECT COUNT(店舗CD) 設定件数,関連仕入先CD FROM M_関連仕入先店舗設定"
	xStr = xStr &            " WHERE 仕入先CD=" & apSelShiireCd & " GROUP BY 関連仕入先CD) TBL_店舗選択"
	xStr = xStr & "   ON M_仕入先.仕入先CD=TBL_店舗選択.関連仕入先CD" 
	
	'WHERE
	xWhere = " WHERE M_仕入先.仕入先CD <> " & apSelShiireCd
	if apstrShiireCdFrom<>"" then
		xWhere = xWhere & " AND M_仕入先.仕入先CD >= " & apstrShiireCdFrom 
	end if
	if apstrShiireCdTo<>"" then
		xWhere = xWhere & " AND M_仕入先.仕入先CD <= " & apstrShiireCdTo
	end if
	if apstrShiireKana <> "" then
	'略称絞込み有り
		xWhere = xWhere & " AND M_仕入先.仕入先略称 like '%" & apstrShiireKana & "%' "
	end if
	select case apintSentaku
	case "0" 
	case "1"
	'略称絞込み有り
		xWhere = xWhere & " AND Not TBL_選択.関連仕入先CD is Null"
	case else
		xWhere = xWhere & " AND TBL_選択.関連仕入先CD is Null"
	end select
	xStr = xStr & xWhere
	xStr = xStr & " ORDER BY M_仕入先.仕入先CD" 
	'仕入先データ取得
	apstrResult = cfMkSearchTbl(xStr,Request("hidPageHoukou"),15,aplngRecNum,aplngShiiresakiCnt,apstrShiiresakiTbl,false)
	
	select case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		call asDispHtml(2)
	case SQL_NG
		'エラー
		call csOutputLogTxt(err.number, "asGetData(meisai.asp):ﾃﾞｰﾀ取得[" & ERR.DESCRIPTION & "]", "Error","gmfe30")
		call asDispHtml(99)
	case else
		'仕入先表示
		call asMeisaiMakeHTML()
	end select
End sub
%>

<%
Sub asMeisaiMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/04/25 Ver 001 新規作成  by 山村
'************************************************************************
Dim btnNext
Dim btnBack
Dim xIdx
Dim xMainNm
Dim xAllCd

Const COL_CD=0
Const COL_NM=1
Const COL_CHECK=2
Const COL_SETTEI=3

	'仕入先略称取得
	xStr = "SELECT 仕入先略称 FROM M_仕入先 WHERE 仕入先CD = " & apSelShiireCd 
	if cfGetSearchData(xStr,xMainNm,false) <> SQL_SUCCESS then
		call asDispHtml(3)
		exit sub
	end if

%>	
<body>

	<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="radSentaku" value="<% = apintSentaku %>">
		<input type="hidden" name="hidShiireCd" value="<% = apSelShiireCd %>">
		<input type="hidden" name="hidShiiresakiCnt" value="<% = aplngShiiresakiCnt - 1 %>">
		<input type="hidden" name="hidDataCnt" value="<% = ubound(apstrShiiresakiTbl,2) %>">
		<input type="hidden" name="hidRecNum" value="<% = aplngRecNum %>">
		<input type="hidden" name="hidShiireCdFrom" value="<% = apstrShiireCdFrom %>"> 
		<input type="hidden" name="hidShiireCdTo" value="<% = apstrShiireCdTo %>">  
		<input type="hidden" name="hidShiireKana" value="<% = apstrShiireKana %>"> 
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%" align="center">
	<tr align="center">
		<td NOWRAP align="center" valign="top">
	<!-- 企業略称表示 -->
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="22px">
			<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先コード</font></td>
			<td width="270px" bgcolor="<% = MASTER_TABLE_FIELD %>"><% = apSelShiireCd %></td></tr>
		<tr height="22px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先略称</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>"><% = xMainNm %></td></tr>
		</table>
<%
	select case apstrResult
	case BUTTON_NONE
		btnBack="disabled"
		btnNext="disabled"
	case BUTTON_NEXT
		btnBack="disabled"
		btnNext=""
	case BUTTON_BACK
		btnBack=""
		btnNext="disabled"
	case BUTTON_BOTH
		btnBack=""
		btnNext=""
	end select
%>
		<input type="hidden" name="hidPageHoukou">
		<table align="center" border="0" cellPadding="0" cellSpacing="0">
		<tr height="23px">
			<td width="85px">
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" onclick="frmKoushin.hidPageHoukou.value=2;ajSubmit(2);" id="button1" name="button1" <%=btnBack%>></td>
			<td width="85px">
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=2;frmKoushin.submit();" id="button1" name="button1" <%=btnBack%>></td>
			<td width="85px">
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=1;frmKoushin.submit();" id="button1" name="button1" <%=btnNext%>></td>
			<td width="85px">
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" onclick="frmKoushin.hidPageHoukou.value=1;ajSubmit(2);" id="button1" name="button1" <%=btnNext%>></td></tr>
		<tr height="23px">
			<td width="85px">
				<input type="button" value="更新" name="txt" style="HEIGHT: 23px; WIDTH: 85px" onclick="ajSubmit(1);" id="button1" name="button1"></td>
			<td width="85px">
				<input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset1" name="reset1"></td>
			<td width="85px">
				<input type="button" value="全選択" style="HEIGHT: 23px; WIDTH: 85px" onclick="jAllCheck(true);" id="button2" name="button2"></td>
			<td width="85px">
				<input type="button" value="選択解除" style="HEIGHT: 23px; WIDTH: 85px" onclick="jAllCheck(false);" id="button2" name="button2"></td></tr>
		</table>
		
		<!-- 仕入先テーブル表示 -->
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<td width="80px" align="center"><font color="white">仕入先コード</font></td>
			<td width="220px" align="right"><font color="white">関連仕入先略称　　(<%=aplngShiiresakiCnt%>件)</font></td>
			<td width="40px" align="center"><font color="white">選択</font></td>
			<td width="80px" align="center"><font color="white">関連仕入先<br>店舗設定</font></td></tr>
<%
	for xIdx=0 to ubound(apstrShiiresakiTbl,2)
%>
		<tr height="23px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<td align="right"><% = apstrShiiresakiTbl(COL_CD,xIdx) %>
				<input type="hidden" name="hidAllShiireCd" value="<% = apstrShiiresakiTbl(COL_CD,xIdx) %>"></td>
			<td align="left"><% = apstrShiiresakiTbl(COL_NM,xIdx) %></td>
			<td align="center">
				<input type="checkbox" name="chkSentaku" value="<% = apstrShiiresakiTbl(COL_CD,xIdx) %>" <% = apstrShiiresakiTbl(COL_CHECK,xIdx) %>></td>
			<td align="center"><% = apstrShiiresakiTbl(COL_SETTEI,xIdx) %><input type="hidden" name="hidSettei" value="<% = apstrShiiresakiTbl(COL_SETTEI,xIdx) %>"></td></tr>
<%
	next
%> 
		</table>
	</form></td></tr></table>
	
<script Language="JavaScript">
<!--
function jAllCheck(jCtl)
{
	if (frmKoushin.chkSentaku.length>1){
		var jIdx;
		for (jIdx=0; jIdx< frmKoushin.chkSentaku.length;jIdx++){
			frmKoushin.chkSentaku[jIdx].checked=jCtl;
		}
	}else{
		frmKoushin.chkSentaku.checked=jCtl;}
}

function ajSubmit(jPha)
{
var jIdx;
var jFlg;

	frmKoushin.hidPhase.value=jPha;
	jFlg=0
	if (frmKoushin.hidSettei.length>1){
		for (jIdx=0;jIdx<frmKoushin.hidSettei.length;jIdx++){
			if (frmKoushin.hidSettei[jIdx].value=="有" && frmKoushin.chkSentaku[jIdx].checked==false){
				jFlg=1;
				break;
			}
		}
	}else{
		if (frmKoushin.hidSettei.value=="有" && frmKoushin.chkSentaku.checked==false){
			jFlg=1;
		}
	}
	if (jFlg==1){
		if (confirm("チェックをはずすと店舗設定している情報も削除されますがよろしいですか？")==false){
			return;
		}
	}
	frmKoushin.submit();
}
//-->
</script>
	</body>
	</html>
	<%
End sub
%>

<%
function afUpdData()
'************************************************************************
'*  関数名　　: Sub afUpdDataMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/04/25 Ver 001 新規作成  by 山村
'************************************************************************
Dim xTemp
Dim xIdx
Dim xTranCnt		'更新件数
Dim xErr
Dim xErrDescription

on error resume next
	
	afUpdData=false
	
	'企業マスタ内データ存在チェック
	xStr = "SELECT 仕入先略称 FROM M_仕入先 WHERE 仕入先CD = " & apSelShiireCd 
	if cfGetSearchData(xStr,xTemp,false) <> SQL_SUCCESS then
		call asDispHtml(3)
		exit function
	end if
		
	objConn.BeginTrans
	
	'関連仕入先マスタのデータ削除
	xStr = "DELETE FROM M_関連仕入先 WHERE 仕入先CD = " & apSelShiireCd 
	xStr = xStr & " AND 関連仕入先CD IN (" & Request("hidAllShiireCd") & ")"
	if Request("chkSentaku")<>"" then
		xStr = xStr & " AND 関連仕入先CD NOT IN (" & Request("chkSentaku") & ")"
	end if

	objConn.execute xStr,xTranCnt

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		if xTranCnt>0 then
			Call csInsLog(0,xStr,xTranCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	Else
		'ｴﾗｰﾛｸﾞ
		xErrDescription=err.Description
		xErr=err.number
		call csOutputLogTxt(xErr, "afUpdData(meisai.asp):ﾃﾞｰﾀ更新[" & xErrDescription & "]", "Error","gmfe30")
		Call csInsLog(0,xStr,0,xErr,xErrDescription,FALSE)
		objConn.RollbackTrans
		call asDispHtml(99)
		exit function
	End If

	'関連仕入先店舗設定マスタのデータ削除
	xStr = "DELETE FROM M_関連仕入先店舗設定 WHERE 仕入先CD = " & apSelShiireCd 
	xStr = xStr & " AND 関連仕入先CD IN (" & Request("hidAllShiireCd") & ")"
	if Request("chkSentaku")<>"" then
		xStr = xStr & " AND 関連仕入先CD NOT IN (" & Request("chkSentaku") & ")"
	end if

	objConn.execute xStr,xTranCnt

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		if xTranCnt>0 then
			Call csInsLog(0,xStr,xTranCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	Else
		'ｴﾗｰﾛｸﾞ
		xErrDescription=err.Description
		xErr=err.number
		call csOutputLogTxt(xErr, "afUpdData(meisai.asp):ﾃﾞｰﾀ更新[" & xErrDescription & "]", "Error","gmfe30")
		Call csInsLog(0,xStr,0,xErr,xErrDescription,FALSE)
		objConn.RollbackTrans
		call asDispHtml(99)
		exit function
	End If

	if Request("chkSentaku")<>"" then
		'登録
		xStr = "INSERT INTO M_関連仕入先("
		xStr = xStr & " 仕入先CD,関連仕入先CD,更新日付,ﾕｰｻﾞID)"
		'SELECT
		xStr = xStr & " SELECT"
		xStr = xStr & " " & apSelShiireCd
		xStr = xStr & ",仕入先CD"
		xStr = xStr & ",'" & cfSetDatetime & "'"
		xStr = xStr & ",'" & aplngUserCd & "'"
		'FROM
		xStr = xStr & " FROM M_仕入先"
		xStr = xStr & " WHERE 仕入先CD IN (" & Request("chkSentaku") & ")"
		xStr = xStr &   " AND 仕入先CD NOT IN (SELECT 関連仕入先CD FROM M_関連仕入先 WHERE 仕入先CD=" & apSelShiireCd & ")"

		objConn.execute xStr,xTranCnt

		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			if xTranCnt>0 then
				Call csInsLog(0,xStr,xTranCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		Else
			'ｴﾗｰﾛｸﾞ
			xErrDescription=err.Description
			xErr=err.number
			call csOutputLogTxt(xErr, "afUpdData(meisai.asp):ﾃﾞｰﾀ更新[" & xErrDescription & "]", "Error","gmfe30")
			Call csInsLog(0,xStr,0,xErr,xErrDescription,FALSE)
			objConn.RollbackTrans
			call asDispHtml(99)
			exit function
		End If
	end if
	
	objConn.CommitTrans
		
	afUpdData=true
	
End function
%>

<% 
Sub asDispHtml(pPhase)
'************************************************************************
'*  関数名　　: asDispHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/04/25 Ver 001 新規作成  by 山村
'************************************************************************
Dim xMsg

	select case pPhase
	case 1
		xMsg = "登録が完了しました"
	case 2
		xMsg = "検索データがありませんでした"
	case 3
		xMsg = "仕入先コード『" & apSelShiireCd & "』が削除されています"
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
%>
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<font color="red"><b><%=xMsg%></b></font></td></tr>
	</table>

</body>
</html>
<%	
end Sub
%>