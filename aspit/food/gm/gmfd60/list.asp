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
'*  ファイル名	: list.asp
'*  版数		: 001
'*  機能概要	: カロリー入力の検索画面を作成
'*  備考		:
'*  更新履歴	: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*				: 2009/04/14 Rev 9.4.14 ﾛｸﾞ出力修正  by tamura
'*				: 2009/12/8 Rev 9.12.8 カロリー計算の補助機能を付加	by Seike
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">

<script Language="JavaScript">
<!--
history.forward(); //ブラウザの戻るボタンを無効化

//デフォルト表示件数の取得
function asSetKensu(){
	var jKensu = csGetCookie("DefaultKensu");
	if (jKensu==""){jKensu=15;}
	frmSearch.selHyoujiKensuList.value=jKensu;
}

//入力チェック
function asNyuryokuChk(){
<%call	csChkSQL("document.frmSearch.txtFrom")%>
<%call	csChkSQL("document.frmSearch.txtTo")%>
<%call	csChkSQL("document.frmSearch.txtName")%>
if (document.frmSearch.txtFrom.value.length>13){
	alert('企業食材コードは13桁以内で入力してください。')
	document.frmSearch.txtFrom.focus()
	return false;
}
if (document.frmSearch.txtTo.value.length>13){
	alert('企業食材コードは13桁以内で入力してください。')
	document.frmSearch.txtTo.focus()
	return false;
}
if (document.frmSearch.txtName.value.length>50){
	alert('企業食材名は50文字以内で入力してください。')
	document.frmSearch.txtName.focus()
	return false;
}
return true;
}

//表示件数セット
function asSetCookie(){
	csSetCookie("DefaultKensu",frmSearch.selHyoujiKensuList.value);
}

//-->
</script>
</head>
<%
	Dim aglngKigyoCd			'企業CD
	Dim apstrGyotaiM()			'業態CD
	Dim apstrTenpoM()			'店舗CD

	Dim aglngTotalData			'検索データ総数

	Dim apArrayDaibunruiData()		'大分類の配列
	Dim apArrayDaibunruiCnt			'大分類のカウント
	DIm apArrayKigyoShiireData()	'仕入先の配列
	DIm apArrayKigyoShiireCnt		'仕入先のカウント
	Dim apFoodInfoUserflg			'食の安心情報サービス使用フラグ
	
	'クッキー処理
	Call csGetCookie
	Call csSetCookie
	
	'メイン
	Call Main
%>

<%
Sub Main()
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'企業CD
	aglngKigyoCd = Session("WK_ComCD")
	
	'食の安心情報サービスを利用しているかチェック
	If afGetFoodInfoKigyo() = False Then Exit Sub
	
	'M_企業仕入先を検索し、データを配列に格納
	If afGetArray_KigyoShiire() = False Then Exit Sub
	
	'M_大分類を検索し、データを配列に格納
	If afGetArray_DaiBunrui() = False Then Exit Sub
	
	'HTML作成
	Call asEditHTML
	
End Sub
%>

<%
Sub asEditHTML	
%>
<body onload="asSetKensu();">
<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table  ALIGN="center" WIDTH="620px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>" style="margin-top: 15px;">
	<!--表示件数-->
	<tr>
		<td NOWRAP WIDTH="15%" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="3">
			<select size="1" id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>件</td>
		<td width="13%" NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="1" align="center">
			<input type="button" value="入力リセット" style="HEIGHT: 22px; WIDTH: 80px" id="reset1" name="resClear" onclick="reset();asSetKensu();">
		</td>
	</tr>
	<tr>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">検索条件</font>
		</td>
		<td NOWRAP WIDTH="35%" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<input type="checkbox" name="ChkUsed" value="1"> 使用分<br>
		</td>
		<td NOWRAP WIDTH="15%" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">企業食材コード</font>
		</td>
		<td NOWRAP WIDTH="35%" bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			<input TYPE="TEXT" NAME="txtFrom" style="width:100px; text-align:right" maxlength="13">～
			<input TYPE="TEXT" NAME="txtTo" style="width:100px; text-align:right" maxlength="13">
		</td>
	</tr>
	<tr>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">仕入先名</font>
		</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>">
			<select size="1" name="selShiiresakiList" style="WIDTH:100%">
				<%Call csMakeList(apArrayKigyoShiireData, 0, 1, Null, True, apArrayKigyoShiireCnt) %>
			</select>
		</td>	
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">名称</font>
		</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			＊<input TYPE="TEXT" NAME="txtName" style="width:182px; text-align:left" maxlength="50">＊
		</td>
	</tr>
	<tr>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">大分類名</font>
		</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>">
			<select size="1" name="selDaiBunrui" style="WIDTH:100%">
				<%Call csMakeList(apArrayDaibunruiData, 0, 1, Null, True, apArrayDaibunruiCnt)%>
			</select>
		</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">対象</font>
		</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			<input type="radio" name="radTaisho" value="0" checked> 全て
			<input type="radio" name="radTaisho" value="1"> 設定済分
			<input type="radio" name="radTaisho" value="2"> 未設定分
		</td>
	</tr>
	<%If apFoodInfoUserflg="1" Then%>
	<tr>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">計算単位</font>
		</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="4">
			<input type="checkbox" name="chkChange" value="1">不一致<font color="red">※栄養成分単位変換の登録がある場合、現在と登録時の計算単位を比較<font>
		</td>
	</tr>
	<%End If%>
	</table>
	<input type="hidden" name="hidPhaseFlg" value="1">
</form>
</body>
</html>
<%
End Sub
%>

<%
Function afGetArray_KigyoShiire()
'************************************************************************
'*  関数名　　    : function afGetArray_KigyoShiire() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の企業仕入先データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　    : 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*			　　　: 2009/04/14 Rev 9.4.14 ﾛｸﾞ出力修正  by tamura
'************************************************************************
	Dim xSql
	
	afGetArray_KigyoShiire = False	
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 仕入先CD"
	xSql = xSql & "     , 仕入先略称"
	xSql = xSql & "  FROM M_企業仕入先"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " ORDER BY 仕入先CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apArrayKigyoShiireCnt, apArrayKigyoShiireData, True)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetArray_KigyoShiire(list.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfd60")
			Call asErrorHTML(99)
			Exit Function
	End Select
	
	'正常終了
	afGetArray_KigyoShiire = True
	
End Function
%>

<%
Function afGetArray_DaiBunrui()
'************************************************************************
'*  関数名　　    : function afGetArray_DaiBunrui() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の大分類データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　    : 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*			　　　: 2009/04/14 Rev 9.4.14 ﾛｸﾞ出力修正  by tamura
'************************************************************************
	Dim xSql
	
	afGetArray_DaiBunrui = False	
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 大分類CD"
	xSql = xSql & "     , 大分類名称"
	xSql = xSql & "  FROM M_大分類"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " ORDER BY 大分類CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apArrayDaibunruiCnt, apArrayDaibunruiData, True)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetArray_DaiBunrui(list.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfd60")
			Call asErrorHTML(99)
			Exit Function
	End Select
	
	'正常終了
	afGetArray_DaiBunrui = True

End Function
%>


<%
Function afGetFoodInfoKigyo()
'************************************************************************
'*  関数名　　    : function afGetArray_KigyoShiire() 
'*  版数　　　    : 001
'*  機能概要　    : 食の安心情報サービス使用区分取得
'*  引数　　　    : 無し
'*  戻り値　　    : True or false
'*  備考　　　    : 
'*  更新履歴　    : 2009/12/8	新規作成	by Seike
'************************************************************************
	Dim xSql
	Dim xTempCnt	'検索用カウント
	Dim xTempTbl()	'検索用テーブル
	
	afGetFoodInfoKigyo = False	
	
	'食の安心情報サービスを利用しているかをチェック
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_企業修正.食の安心情報サービス使用区分"
	xSql = xSql & "  FROM M_企業 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD "
	xSql = xSql & " WHERE M_企業.企業CD = " & aglngKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_SUCCESS
			apFoodInfoUserflg = xTempTbl(1,0)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetFoodInfoKigyo(list.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfd60")
			Call asErrorHTML(99)
			Exit Function
	End Select	
	
	'正常終了
	afGetFoodInfoKigyo = True
	
End Function
%>

<%
Sub asErrorHTML(vErrCd)
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: vErrCd : エラーコード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/01 Ver 001 版数を001とする  by t.tanaka
'*			　: 2009/04/14 Rev 9.4.14 ﾛｸﾞ出力修正  by tamura
'************************************************************************
%>
<script language="JavaScript">
<!--
function afDATA_NONE_HTML()
{
	top.location.href = "error.asp?errorCd=<%= vErrCd%>&Phase=0";
}
-->
</script>
<body onload="afDATA_NONE_HTML();">
</body>
</html>
<%	
End Sub
%>
