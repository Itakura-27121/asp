<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名	: list.asp
'*  版数		: 002
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴	: 2004/04/06 Ver 001 版数を001とする  by toho大森
'*				: 2010/05/28 Ver 002 閉店店舗対応 by 鈴木
'************************************************************************
	Dim apintErrCd			'エラーコード
	Dim aplngLogonKigyoCd	'引継企業コード
	'企業セレクトボックス用変数
	Dim aparrKigyoDataTbl()
	Dim aplngKigyoDataCnt
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "frmSearch.Taisyo_Year", "frmSearch.Taisyo_Month", "frmSearch.Taisyo_Day","Youbi" %>
	return true;
}

-->
</script>
</head>
<%
	'メイン
	Call asMain
%>

<%
Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'引継情報を変数に格納
	aplngLogonKigyoCd = Session("wk_ComCD")
	
	'マスタ情報の取得(FC登録先)
	If Not afGetKigyo() Then
		Call asErr_HTML
		Exit Sub
	End If
	
	'HTML生成
	Call asMakeHTML()
	
End Sub
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名		: Function afGetKigyo() 
'*  版数　　	: 001
'*  機能概要	: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　	: 無し
'*  戻り値　	: True:成功、False:失敗
'*  備考		: FCｻﾞｰ企業を検索
'*  更新履歴	: 2004/03/30 Ver 001 版数を001とする  by toho大森
'*				: 2010/05/28 Ver 002 閉店店舗対応、共通処理化  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xstrKitenbi
	
	afGetKigyo = False
	
	'基点日の取得
	Select Case cfGetKijunbi(aplngLogonKigyoCd, xstrKitenbi, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(list.asp):基点日取得エラー(" & err.Description & ")", "Error","gkr200")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = "マスタに必要なデータがありません(企業・店舗マスタ)"
			Exit Function
	End Select
	
	'企業配列取得
	Select Case cfGetKigyoR(aplngLogonKigyoCd, xstrKitenbi, 0, aplngKigyoDataCnt, aparrKigyoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(list.asp):企業配列取得エラー(" & err.Description & ")", "Error","gkr200")
			apintErrCd = "データベースエラー(管理者に問い合わせてください)"
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = "マスタに必要なデータがありません(企業・店舗マスタ)"
			Exit Function
	End Select
	
	'正常終了
	afGetKigyo = True
End Function
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　    : Sub asMakeHTML() 
'*  版数　　　    : 001
'*  機能概要　    : 検索画面HTMLを生成する
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　    : 2010/05/28 Ver 001 asMainから分離 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xintY
	Dim xintM
	Dim xintD
	
	xintY = DatePart("yyyy",Now)
	xintM = DatePart("m",Now)
	xintD = DatePart("d",Now)
%>
<center>
<body onload="document.frmSearch.Taisyo_Year.focus();afGetYoubi();">
<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table>
	<tr>
		<td align="center">
			<input type="hidden" name="hidKigyoCd" value="<%=aplngLogonKigyoCd%>">
			<p>
			<table width="340px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
			<!--FC企業名-->
			<tr bgcolor="<% = BUYING_TABLE_TITLE %>">
				<td nowrap ALIGN="left" WIDTH="80px" >
					<font color="white">FC企業名</font>
				</td>
				<td nowrap height="20px" bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2">
					<select size="1" id="selKigyoId" name="selKigyo" style="WIDTH:100%">
						<%Call csMakeList(aparrKigyoDataTbl, 0, 1, Null, False, aplngKigyoDataCnt)%>
					</select>
				</td>
			</tr>
			<!--対象日-->
			<tr>
				<td nowrap width="80px" height="20px" bgcolor="<% = BUYING_TABLE_TITLE %>">
					<font color="white">対象日</font>
				</td>
				<td nowrap width="260px" height="20px" bgcolor="<% = BUYING_TABLE_FIELD %>">
					<select size="1" id="Taisyo_Year" name="Taisyo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();">
						<%For xIdx = xintY - 2 To xintY + 2%>
						<option value="<%= xIdx%>" <%If xIdx = xintY Then Response.Write("selected") End If%>><%= xIdx%></option>		
						<%next%>
					</select>年
					<select size="1" id="Taisyo_Month" name="Taisyo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
						<%For xIdx = 1 To 12%>
						<option value="<%= Right("0" & CStr(xIdx), 2)%>" <%If xIdx = xintM Then Response.Write("selected") End If%>><%= xIdx%></option>		
						<%Next%>
					</select>月
					<select size="1" id="Taisyo_Day" name="Taisyo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
						<%For xIdx = 1 To 31%>
						<option value="<%= Right("0" & CStr(xIdx), 2)%>" <%If xIdx = xintD Then Response.Write("selected") End If%>><%= xIdx%></option>			
						<%Next%>
					</select>日
					<font id="Youbi"></font>
				</td>
			</tr>
			<!--集計対象-->
			<tr bgcolor="<% = BUYING_TABLE_TITLE %>">
				<td nowrap ALIGN="left" width="80px" >
					<font color="white">明細形式</font>
				</td>
				<td nowrap height="20px" bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2">
					<input type="radio" name="rdoItem" value="0" onclick="hidMeisaiType.value=0;" checked>FC企業毎
					<input type="radio" name="rdoItem" value="1" onclick="hidMeisaiType.value=1;">支払先別合計
					<input type="hidden" name="hidMeisaiType" value="0">
				</td>
			</tr>
			</table>
			<br>
			<input type="button" value="入力リセット" style="HEIGHT: 26px; WIDTH: 80px" onclick="reset();afGetYoubi();hidMeisaiType.value=0;" name="btnReset">
		</td>
	</tr>
	</table>
</form>
</body>
</center>
</html>
<%
End Sub
%>

<%
Sub asErr_HTML()
'************************************************************************
'*  関数名　　: Sub asErr_HTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "Data_none.asp?errMsg=<% = apintErrCd %>"
}
-->
</script>
<body OnLoad="GotoError();">
</body>
<%
End Sub
%>
