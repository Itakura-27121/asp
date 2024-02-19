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
'*  ファイル名	: kensaku.asp
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴　　: 2010/10/26 Rev 10.10.26 新規作成(gdr060流用) by M.Iiduka
'*             : Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	'変数宣言
	Dim apintErrCd	                  'エラー処理コード

	'請求コントロールマスタ
	Dim apstrMstSeiYM_Kigyo		      '企業請求対象年月
	Dim apstrMstSeiYM_Gyosya	      '業者請求対象年月
	Dim apstrMstSeiYM_Maker		      'メーカー請求対象年月
	Dim apstrZeroSeikyuSyoStopMonth   'ゼロ円請求書発行停止年月
	Dim apstrTextZeroSeikyuSyoStopMonth   'ゼロ円請求書発行停止年月(表示用)
	
%>


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//表示件数セット
function asSetCookie(jKensu)
{		
	csSetCookie("DefaultKensu",jKensu);
}

//デフォルト表示件数の取得
function asSetKensu()
{
	var jKensu = csGetCookie("DefaultKensu");
	if (jKensu==""){jKensu=15;}
		
	frmKensaku.selHyoujiKensuList.value=jKensu;
}

var Win;

//出力用aspをオープンする
function asOpenRpt()
{	
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open("","RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	frmKensaku.submit();	
}

//対象期間チェック
function afTaisyobiChk()
{
	var ymf;
	var ymt;

	ymf = frmKensaku.TaishoFrom_Month.value;
	ymt = frmKensaku.TaishoTo_Month.value;
	if (frmKensaku.TaishoFrom_Year.value + ymf > 
		frmKensaku.TaishoTo_Year.value   + ymt){
		alert("日付の範囲指定が誤っています");
		return false;
	}
	
	//「請求書番号」数値チェック
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmKensaku.txtSeiNoFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmKensaku.txtSeiNoFrom" %>

	return true;
}
-->
</script>
</head>

<%
	'クッキー操作関数呼び出し
	Call csSetCookie
	Call csGetCookie
	
	'主処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/10/26 Rev 10.10.26 新規作成(gdr060流用) by M.Iiduka
'*           : Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'ゼロ円請求書発行停止年取得
	If Not afGetSeikyuControl() Then
	    Call asErrorHTML
		Exit Sub
	End If
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Function afGetSeikyuControl()
'************************************************************************
'*  関数名　　: Function afGetSeikyuControl()
'*  機能概要　: 請求コントロールマスタから「ゼロ円請求書発行停止年月」取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xSql
	Dim xZeroSeikyuSyoStopDate
	
	afGetSeikyuControl = False
	
	'請求コントロールマスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT ゼロ円請求書発行停止年月"
	xSql = xSql & "  FROM D_請求ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
	xSql = xSql & " WHERE ID = 0"
	'SQL実行
	Select Case cfGetSearchData(xSql, xZeroSeikyuSyoStopDate, True)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afGetSeikyuControl(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gdr100")
			apintErrCd = 99
			Exit Function
	End Select

    '変数にセット
	apstrZeroSeikyuSyoStopMonth  = xZeroSeikyuSyoStopDate
	apstrTextZeroSeikyuSyoStopMonth  = Replace(Trim(CStr(xZeroSeikyuSyoStopDate)), "/", "年")
	
	afGetSeikyuControl = True
	
End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML()
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/26 Rev 10.10.26 新規作成(gdr060流用) by M.Iiduka
'*           : Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xintY
	Dim xintM
	Dim xIdx

	'請求対象年月の初期値を取得
	xintY = CInt(DatePart("yyyy",now))
	xintM = CInt(DatePart("m",now))
	
	if xintM = 1 then
		xintY = xintY - 1
		xintM = 12
	else
		xintM = xintM - 1
	end if

%>
<body onload="asSetKensu()">
<form action method="POST" name="frmKensaku">
<table height="100%" width="100%" align="center">
<tr>
	<td>
		<table width="380px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="80px" bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td nowrap width="300px" bgcolor="<% = GD_TABLE_FIELD %>">
				<select size="1" name="selHyoujiKensuList" style="width:45px" onchange="asSetCookie(this.value)">
					<%For xIdx = 5 To 50 Step 5%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
					<%next%>
				</select>件
			</td>
		</tr>
		<tr>
			<td nowrap bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">請求年月</font>
			</td>
			<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">
				<select size="1" name="TaishoFrom_Year" style="width:55px">
					<%For xIdx = (xintY - 1) To xintY %>
					<option value="<%= xIdx%>" <%If xIdx = xintY Then Response.Write("selected") End If%>><%=xIdx%></option>		
					<%Next%>
				</select>
				年
				<select size="1" name="TaishoFrom_Month" style="width:40px">
					<%For xIdx = 1 To  12%>
					<option value="<%= Right("00" & xIdx, 2)%>" <%If xIdx = xintM Then Response.Write("selected") End If%>><%=xIdx%></option>
					<%Next%>
				</select>
				月&nbsp;～
				<select size="1" name="TaishoTo_Year" style="width:55px">
					<%For xIdx = (xintY - 1) To xintY %>
					<option value="<%= xIdx%>" <%If xIdx = xintY Then Response.Write("selected") End If%>><%=xIdx%></option>		
					<%Next%>
				</select>
				年
				<select size="1" name="TaishoTo_Month" style="width:40px">
					<%For xIdx = 1 To  12%>
					<option value="<%= Right("00" & xIdx, 2)%>" <%If xIdx = xintM Then Response.Write("selected") End If%>><%=xIdx%></option>
					<%Next%>
				</select>
				月
			</td>		
		</tr>
		<tr>
			<td nowrap bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">請求書番号</font>
			</td>
			<td nowrap bgcolor="<% = GD_TABLE_FIELD %>">
				<input type="text" name="txtSeiNoFrom" style="width:100px;" maxlength="11" style="text-align:right">
			</td>
		</tr>
		</table>
		<table>
		    <tr>
			    <font color="red">※<% = apstrTextZeroSeikyuSyoStopMonth %>月度以降は金額が0円の請求書は表示されません</font>
		    </tr>
		</table>
	</td>
</tr>
</table>
<input type="hidden" name="hidHakkoKbn" value="0">
<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
<input type="hidden" name="hidSessionId" value="<% = session.SessionID %>">
<input type="hidden" name="hidZeroSeikyuSyoStopMonth" value="<%=apstrZeroSeikyuSyoStopMonth%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML()
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 24.2.9  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = apintErrCd %>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>
