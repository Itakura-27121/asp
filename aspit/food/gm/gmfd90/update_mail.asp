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
'*  ファイル名　  : update_mail.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 発注ｺﾒﾝﾄﾒｰﾙ受信設定登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.6 新規作成  by tamura
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
</head>

<%

Const MODE_DISP = "0"	'詳細表示モード時
Const MODE_ADD = "1"	'登録モード時
Const MODE_UPD = "2"	'更新モード時
Const MODE_DEL = "3"	'削除モード時

Dim apintPhase				'更新フェイズ（else:登録表示,0:更新表示,1:登録,2:更新）
Dim aplngKigyoCd			'企業コード	
Dim aplngEigyoCd			'営業所コード
Dim apintJyushinKbn			'ﾒｰﾙ送信区分(0:常時,1:データ有時)
Dim apstrEigyosyoM()		'M_仕入先営業所データ
Dim apintEigyosyoCnt		'営業所件数
Dim apJyushinTime			'受信時刻
Dim apstrData()				'登録ﾃﾞｰﾀ格納配列
Dim apintCnt				'ﾃﾞｰﾀ件数
	
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "Main(update_mail.asp):ﾃﾞｰﾀﾍﾞｰｽ接続失敗 " & Err.Description & "【SQL】" & xSql, "Error","gmfd90")
		call asDisplayMsg(99)
		exit sub
	end if

	'引継情報を変数に格納
	apintPhase			= Request("hidPhase")
	aplngKigyoCd	= Request("hidKigyoCd")			
	aplngEigyoCd = Request("selEigyo")			
	if aplngEigyoCd="" then
		aplngEigyoCd="9999"
	end if
	apintJyushinKbn = Request("radJyushinKbn")
	apJyushinTime = Request("selJyushinH") & ":" & Request("selJyushinM")
	if apJyushinTime=":" then
		apJyushinTime=""
	end if


	'Listbox用のデータを取得(登録時のみ）
	select case cstr(apintPhase)
	case MODE_DISP
		'ﾃﾞｰﾀ取得
		if Not(afGetData) then exit sub
		call asUpdEditHTML
	case MODE_ADD
		if Not(afAddData) then exit sub
	case MODE_UPD
		if Not(afUpdData) then exit sub
	case MODE_DEL
		if Not(afDelData) then exit sub
	case else
		'ﾃﾞｰﾀ取得
		if Not(afGetMst) then exit sub
		call asAddEditHTML
	end select

end sub
%>



<%
Function afGetMst()
'************************************************************************
'*  関数名　　: afGetMst() 
'*  版数　　　: 001
'*  機能概要　: ﾏｽﾀﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 正常: true, 失敗: false
'*  備考　　　:
'*  更新履歴  : Rev 12.8.6 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xSql
Dim xResult

	afGetMst = false

	'営業所ﾏｽﾀ検索
	xSql = "SELECT 9999,'全営業所' FROM M_仕入先 WHERE 仕入先CD = " & Session("WK_ComCD")
	xSql = xSql & " UNION SELECT 0,'営業所未設定' FROM M_仕入先 WHERE 仕入先CD = " & Session("WK_ComCD")
	xSql = xSql & " UNION SELECT convert(money,営業所CD),営業所名称 "
	xSql = xSql & " FROM M_仕入先営業所"
	xSql = xSql & " WHERE 仕入先CD = " & Session("WK_ComCD")
	xSql = xSql & " ORDER BY 1"

	xResult = cfMkArraySearchData(xSql, apintEigyosyoCnt, apstrEigyosyoM, false)

	Select Case xResult
	Case SQL_DATA_NONE	'ﾃﾞｰﾀなし(仕入先もない)
		Call asDisplayMsg(1)
		Exit Function
	Case SQL_NG		' SQLエラー発生
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afGetMst(update_mail.asp):" & Err.Description & "【SQL】" & xSql, "Error","gmfd90")
		Call asDisplayMsg(99)
		Exit Function
	End Select

	afGetMst = true
	
End Function
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 12.8.6 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xSql
Dim xResult
	
	afGetData=false

	xSql = "SELECT"
	xSql = xSql & " TBL_ﾒｲﾝ.営業所CD"
	xSql = xSql & ",CASE WHEN TBL_ﾒｲﾝ.営業所CD=9999 THEN '全営業所' ELSE IsNull(M_仕入先営業所.営業所名称,'') END"
	xSql = xSql & ",TBL_ﾒｲﾝ.ﾒｰﾙｱﾄﾞﾚｽ"
	xSql = xSql & ",TBL_ﾒｲﾝ.受信区分"
	xSql = xSql & ",TBL_ﾒｲﾝ.受信時刻"
	'FROM
	xSql = xSql & " FROM (SELECT * FROM M_発注ｺﾒﾝﾄﾒｰﾙ受信設定"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql &	" AND 仕入先CD=" & Session("WK_ComCD")
	xSql = xSql &	" AND 営業所CD=" & aplngEigyoCd
	xSql = xSql &	" AND ﾒｰﾙｱﾄﾞﾚｽ='" & Request("txtMail") & "'"
	xSql = xSql & ") TBL_ﾒｲﾝ"
	'JOIN
	xSql = xSql & " LEFT JOIN M_仕入先営業所"
	xSql = xSql &   " ON TBL_ﾒｲﾝ.仕入先CD=M_仕入先営業所.仕入先CD"
	xSql = xSql &  " AND CONVERT(MONEY,TBL_ﾒｲﾝ.営業所CD)=CONVERT(MONEY,M_仕入先営業所.営業所CD)"
	'ORDER
	xSql = xSql & " ORDER BY TBL_ﾒｲﾝ.ﾒｰﾙｱﾄﾞﾚｽ,TBL_ﾒｲﾝ.営業所CD"
		
	xResult = cfMkArraySearchData(xSql, apintCnt, apstrData, false)

	Select Case xResult
	Case SQL_NG			'SQLエラー発生
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afGetData(update_mail.asp):" & Err.Description & "【SQL】" & xSql, "Error","gmfd90")
		Call asDisplayMsg(99)
		Exit Function
	End Select

	afGetData=true
	
End Function
%>

<%
Sub asAddEditHTML()
'************************************************************************
'*  関数名　　: asAddEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規時HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  　　　　  : Rev 12.8.6 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xRow

'HTML作成
%>
<script Language="JavaScript">
<!--

function ajAddData(){
	if (csFuncIsBlank(frmUpdate.txtMail,"メールアドレス")==false){return}
	if (csFuncChkZenkaku(frmUpdate.txtMail)==false){return}
	if (csMailAddChk(frmUpdate.txtMail,"メールアドレス")==false){
		frmUpdate.txtMail.focus();
		return
	}
	if (frmUpdate.selJyushinH.value!="" || frmUpdate.selJyushinM.value!=""){
		if (frmUpdate.selJyushinH.value+":"+frmUpdate.selJyushinM.value=="05:30"){
			alert("受信時刻は05:30以外を設定して下さい");
			frmUpdate.selJyushinH.focus();
			return false;
		}
		if ((frmUpdate.selJyushinH.value!="" && frmUpdate.selJyushinM.value=="") || (frmUpdate.selJyushinH.value=="" && frmUpdate.selJyushinM.value!="")){
			alert("受信時刻の設定が誤っています");
			frmUpdate.selJyushinH.focus();
			return false;
		}
	}
	if (confirm("登録しますか？")){
		frmUpdate.submit();
	}else{
		return false;
	}
}
<%
	call csMailAddChk 
	call csFuncIsBlank
	call csFuncChkZenkaku
%>


//-->
</script>

<body>
<center>
	<form action="update_mail.asp" method="post" name="frmUpdate" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="<%=MODE_ADD%>">
	<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">

	<table width="90%" Align="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup width="15%">
	<colgroup width="25%">
	<colgroup width="10%">
	<colgroup width="40%">
	<colgroup width="10%">
	<tr height="25px">
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %> nowrap><font color="white">営業所名</font></td>
		<td colspan="3" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select size="1" style="width:50%" name="selEigyo">
<%
	call csMakeList(apstrEigyosyoM,0,1,null,false,apintEigyosyoCnt)
%>	
			</select></td>
		<td align="center" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="button" name="btnInsert" value="登録" onclick="ajAddData();">
		</td>
	</tr>
	<tr height="25px">
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %> nowrap><font color="white">メールアドレス</font></td>
		<td colspan="4" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="text" style="width:80%;"  name="txtMail" value="" maxlength="50">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
	<tr height="25px">
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %> nowrap><font color="white">受信区分</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %> nowrap>
			<input type="radio" name="radJyushinKbn" value="0" checked>常時
			<input type="radio" name="radJyushinKbn" value="1">コメント有時</td>
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %> nowrap><font color="white">受信時刻</font></td>
		<td colspan="2" align="left" bgcolor=<% = MASTER_TABLE_FIELD %> nowrap>
			<select size="1" style="width:40px" name="selJyushinH">
				<option value=""></option>
<%
	for xRow=0 to 23 
		if xRow<>6 then
			Response.Write "<option value=" & cfZeroFmt(xRow,2) & ">" & cfZeroFmt(xRow,2) & "</option>"
		end if
	next
%>
			</select>：
			<select size="1" style="width:40px" name="selJyushinM">
				<option value=""></option>
				<option value="00">00</option>
				<option value="30">30</option>
			</select>
			&nbsp;&nbsp;※指定無しの場合、発注締処理時に送信されます。
			</td></tr>
	</table>

	</form>
	</center>
</body>
</html>
<%
end sub
%>

<%
Sub asUpdEditHTML()
'************************************************************************
'*  関数名　　: asUpdEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新時HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  　　　　  : Rev 12.8.6 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xJyushin(1)
Dim xSelected
Dim xRow

	if apstrData(3,0)="0" then
		xJyushin(0)="checked"
		xJyushin(1)=""
	else
		xJyushin(0)=""
		xJyushin(1)="checked"
	end if
%>
<script Language="JavaScript">
<!--
function ajUpdData(){
	if (frmUpdate.selJyushinH.value!="" || frmUpdate.selJyushinM.value!=""){
		if (frmUpdate.selJyushinH.value+":"+frmUpdate.selJyushinM.value=="05:30"){
			alert("受信時刻は05:30以外を設定して下さい");
			frmUpdate.selJyushinH.focus();
			return false;
		}
		if ((frmUpdate.selJyushinH.value!="" && frmUpdate.selJyushinM.value=="") || (frmUpdate.selJyushinH.value=="" && frmUpdate.selJyushinM.value!="")){
			alert("受信時刻の設定が誤っています");
			frmUpdate.selJyushinH.focus();
			return false;
		}
	}
	if (confirm("更新しますか？")){
		frmUpdate.hidPhase.value=<%=MODE_UPD%>;
		frmUpdate.submit();
	}else{
		return false;
	}
}
function ajDelData(){
	if (confirm("削除しますか？")){
		frmUpdate.hidPhase.value=<%=MODE_DEL%>;
		frmUpdate.submit();
	}else{
		return false;
	}
}
//-->
</script>
<body>

	<form action="update_mail.asp" method="post" name="frmUpdate" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="<%=MODE_UPD%>">
	<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">
	<input type="hidden" name="selEigyo" value="<%=aplngEigyoCd%>">
	<input type="hidden" name="txtMail" value="<%=Request("txtMail")%>">

	<table width="90%" Align="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup width="15%">
	<colgroup width="25%">
	<colgroup width="10%">
	<colgroup width="40%">
	<colgroup width="10%">
	<tr height="25px">
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %> nowrap><font color="white">営業所名</font></td>
		<td colspan="3" align="left" bgcolor=<% = MASTER_TABLE_FIELD %> nowrap>&nbsp;<%=apstrData(1,0)%></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %> nowrap>
			<input type="button" value="更新" style="WIDTH: 50px" onclick="ajUpdData();" id="btnUpd" name="btnUpd">&nbsp;&nbsp;
			<input type="button" value="削除" style="WIDTH: 50px" onclick="ajDelData();" id="btnDel" name="btnDel">
		</td>
	</tr>
	<tr height="25px">
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %> nowrap><font color="white">メールアドレス</font></td>
		<td colspan="4" align="left" bgcolor=<% = MASTER_TABLE_FIELD %> nowrap>
			&nbsp;<%=apstrData(2,0)%></td></tr>
	<tr height="25px">
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %> nowrap><font color="white">受信区分</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %> nowrap>
			<input type="radio" name="radJyushinKbn" value="0" <%=xJyushin(0)%>>常時
			<input type="radio" name="radJyushinKbn" value="1" <%=xJyushin(1)%>>コメント有時</td>
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %> nowrap><font color="white">受信時刻</font></td>
		<td align="left" colspan="2" bgcolor=<% = MASTER_TABLE_FIELD %> nowrap>
			<select size="1" style="width:40px" name="selJyushinH">
				<option value=""></option>
<%
	for xRow=0 to 23 
		xSelected=""
		if cfZeroFmt(xRow,2)= LEFT(apstrData(4,0),2) then
			xSelected="selected"
		end if
		if xRow<>6 then
			Response.Write "<option value=" & cfZeroFmt(xRow,2) & " " & xSelected & ">" & cfZeroFmt(xRow,2) & "</option>"
		end if
	next
%>
			</select>：
			<select size="1" style="width:40px" name="selJyushinM">
				<option value=""></option>
<%
	for xRow=0 to 30 step 30 
		xSelected=""
		if cfZeroFmt(xRow,2)= RIGHT(apstrData(4,0),2) then
			xSelected="selected"
		end if
		Response.Write "<option value=" & cfZeroFmt(xRow,2) & " " & xSelected & ">" & cfZeroFmt(xRow,2) & "</option>"
	next
%>
			</select>
			&nbsp;&nbsp;※指定無しの場合、発注締処理時に送信されます。
			</td></tr>
	</table>

	</form>
	</center>
</body>
</html>

<%
end sub
%>

<%
function afAddData()
'************************************************************************
'*  関数名　　: afAddData() 
'*  版数　　　: 001
'*  機能概要　: 新規登録処理
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 12.8.6 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xSql
Dim xErrNo
Dim xErrMsg
Dim apintRecCont

On error resume next

	afAddData=false
	
	xSql = "SELECT * FROM M_発注ｺﾒﾝﾄﾒｰﾙ受信設定"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql &	" AND 仕入先CD=" & Session("WK_ComCD")
	xSql = xSql &	" AND 営業所CD=" & aplngEigyoCd
	xSql = xSql &	" AND ﾒｰﾙｱﾄﾞﾚｽ='" & Request("txtMail") & "'"
	
	objRS.Open xSql,objConn,3
	
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afAddData(update_mail.asp):" & Err.Description & "【SQL】" & xSql, "Error","gmfd90")
		call asDisplayMsg(99)
		exit function
	end if
	
	if Not(objRS.eof) then
		call asDisplayMsg(2)
		objRS.close
		exit function
	end if
	
	objRS.close
	
	xSql = "INSERT INTO M_発注ｺﾒﾝﾄﾒｰﾙ受信設定"
	xSql = xSql & " (企業CD,仕入先CD,営業所CD,ﾒｰﾙｱﾄﾞﾚｽ,受信区分,受信時刻,ﾕｰｻﾞID,更新日付)"
	xSql = xSql & " VALUES"
	xSql = xSql & " ("
	xSql = xSql & aplngKigyoCd				'企業CD
	xSql = xSql & "," & Session("WK_ComCD")			'仕入先CD
	xSql = xSql & "," & aplngEigyoCd				'営業所CD
	xSql = xSql & ",'" & Request("txtMail") & "'"	'ﾒｰﾙｱﾄﾞﾚｽ
	xSql = xSql & "," & apintJyushinKbn				'送信区分
	xSql = xSql & ",'" & apJyushinTime & "'"		'送信時刻
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'" & cfSetDatetime() & "'"
	xSql = xSql & ")"
	
	objConn.execute xSql,apintRecCont
	
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afAddData(update_mail.asp):" & Err.Description & "【SQL】" & xSql, "Error","gmfd90")
		CALL csInsLog(1,xSql,0,xErrNo,xErrMsg,FALSE)
		call asDisplayMsg(96)
		exit function
	else
		CALL csInsLog(1,xSql,apintRecCont,xErrNo,xErrMsg,FALSE)
	end if
	
	afAddData=true

'HTML作成
%>
<body onload="parent.fraCommand.frmIchiran.submit();parent.fraCommand.frmShinki.submit();">	
</body>
</html>
<%	
end function
%>

<%
function afUpdData()
'************************************************************************
'*  関数名　　: afUpdData() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 12.8.6 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xSql
Dim xErrNo
Dim xErrMsg
Dim apintRecCont

On error resume next

	afUpdData=false
	
	xSql = "SELECT * FROM M_発注ｺﾒﾝﾄﾒｰﾙ受信設定"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql &	" AND 仕入先CD=" & Session("WK_ComCD")
	xSql = xSql &	" AND 営業所CD=" & aplngEigyoCd
	xSql = xSql &	" AND ﾒｰﾙｱﾄﾞﾚｽ='" & Request("txtMail") & "'"
	
	objRS.Open xSql,objConn,3
	
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afUpdData(update_mail.asp):" & Err.Description & "【SQL】" & xSql, "Error","gmfd90")
		call asDisplayMsg(99)
		exit function
	end if
	
	if objRS.eof then
		call asDisplayMsg(3)
		objRS.close
		exit function
	end if
	
	objRS.close
	
	xSql = "UPDATE M_発注ｺﾒﾝﾄﾒｰﾙ受信設定 SET"
	xSql = xSql & " 受信区分=" & apintJyushinKbn
	xSql = xSql & ",受信時刻='" & apJyushinTime & "'"
	xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
	xSql = xSql & ",更新日付='" & cfSetDatetime() & "'"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql &	" AND 仕入先CD=" & Session("WK_ComCD")
	xSql = xSql &	" AND 営業所CD=" & aplngEigyoCd
	xSql = xSql &	" AND ﾒｰﾙｱﾄﾞﾚｽ='" & Request("txtMail") & "'"
	
	objConn.execute xSql,apintRecCont
	
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afUpdData(update_mail.asp):" & Err.Description & "【SQL】" & xSql, "Error","gmfd90")
		CALL csInsLog(1,xSql,0,xErrNo,xErrMsg,FALSE)
		call asDisplayMsg(97)
		exit function
	else
		CALL csInsLog(1,xSql,apintRecCont,xErrNo,xErrMsg,FALSE)
	end if
	
	afUpdData=true

'HTML作成
%>
<body onload="parent.fraCommand.frmIchiran.submit();parent.fraCommand.frmShinki.submit();">	
</body>
</html>
<%	
end function
%>


<%
function afDelData()
'************************************************************************
'*  関数名　　: afDelData() 
'*  版数　　　: 001
'*  機能概要　: 削除処理
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 12.8.6 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xSql
Dim xErrNo
Dim xErrMsg
Dim apintRecCont

On error resume next

	afDelData=false
	
	xSql = "DELETE FROM M_発注ｺﾒﾝﾄﾒｰﾙ受信設定"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql &	" AND 仕入先CD=" & Session("WK_ComCD")
	xSql = xSql &	" AND 営業所CD=" & aplngEigyoCd
	xSql = xSql &	" AND ﾒｰﾙｱﾄﾞﾚｽ='" & Request("txtMail") & "'"
	
	objConn.execute xSql,apintRecCont
	
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afDelData(update_mail.asp):" & Err.Description & "【SQL】" & xSql, "Error","gmfd90")
		CALL csInsLog(1,xSql,0,xErrNo,xErrMsg,FALSE)
		call asDisplayMsg(98)
		exit function
	else
		CALL csInsLog(1,xSql,apintRecCont,xErrNo,xErrMsg,FALSE)
	end if
	
	afDelData=true

'HTML作成
%>
<body onload="parent.fraCommand.frmIchiran.submit();parent.fraCommand.frmShinki.submit();">	
</body>
</html>
<%	
end function
%>


<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: pErr:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 12.8.6 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xMsg

	select case pErr
	case "1"
		xMsg = "仕入先マスタが削除されています"
	case "2"
		xMsg = "同一設定が既に登録されています"
	case "3"
		xMsg = "他のユーザによりデータが削除されています"
	case "96"
		xMsg = "登録処理に失敗しました"
	case "97"
		xMsg = "更新処理に失敗しました"
	case "98"
		xMsg = "削除処理に失敗しました"
	case else
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select

'HTML作成
%>
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<center><font color="red" ><strong><%=xMsg%></strong></font></center></td></tr>
	</table>
	
</body>
</html>
<%	
end sub
%>

