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
'*  ファイル名	: kensaku.asp
'*  版数		: 001
'*  機能概要	: 検索画面を表示
'*  備考		: ザー機能
'*  更新履歴	: 2010/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
	
	'■ 変数宣言
	Dim aplngKigyoCd		'企業コード
    Dim apintTenpoCd		'店舗コード
    Dim apstrSysDate		'システム日付
	Dim apstrTenpoKbn		'店舗区分
	Dim apstrKitenbi		'基点日
	Dim apintErrCd			'エラーコード
	'企業選択用データ
	Dim aparrKigyoDataTbl()	'企業データ配列
	Dim apintKigyoDataCnt	'企業データ件数
	Dim apstrAllKigyoCd		'全企業CD
	'店舗選択用データ
	Dim aparrTenpoDataTbl()	'店舗名格納配列
	Dim apintTenpoDataCnt	'店舗件数
	'科目選択用データ
	Dim aparrKamokuDataTbl()'科目格納ﾃｰﾌﾞﾙ
	Dim apintKamokuDataCnt	'科目件数
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
</head>

<script language="javascript">
<!--

history.forward(); 

// 店舗検索ウィンドウclose
function afjWinClose()
{
	if(window.subWin){
		window.subWin.close();
	}
}

// クッキー保存
function asjSetCookie()
{
	// 明細出力
	csSetCookie("Meisai", frmKensaku.hidMeisai.value);
}

// クッキーより取得
function asGetCookie()
{
	// 明細出力
	var xMeisai = csGetCookie("Meisai");
	if ((xMeisai != "0") && (xMeisai != "1")) {xMeisai = 0;}
	frmKensaku.hidMeisai.value = parseInt(xMeisai);
	frmKensaku.rdoMeisai[parseInt(xMeisai)].checked= true;
}

// 開始日 曜日セット
function afGetYoubiFr()
{
	<% csGetDayname "frmKensaku.selFromY", "frmKensaku.selFromM", "frmKensaku.selFromD","idYoubiFr" %>
}
// 終了日 曜日セット
function afGetYoubiTo()
{
	<% csGetDayname "frmKensaku.selToY", "frmKensaku.selToM", "frmKensaku.selToD","idYoubiTo" %>
}

// 検索実行前(command.aspから呼び出し)
function afjNyuryokuChk(){
	
	// クッキー保存処理
	asjSetCookie();
	
	// 購入日
	<%csChkDate "frmKensaku.selFromY","frmKensaku.selFromM","frmKensaku.selFromD"%>
	<%csChkDate "frmKensaku.selToY","frmKensaku.selToM","frmKensaku.selToD"%>
	<% csDatecompare "frmKensaku.selFromY","frmKensaku.selFromM","frmKensaku.selFromD","frmKensaku.selToY","frmKensaku.selToM","frmKensaku.selToD" %>

	return true;
}

// 店舗選択ボタン押下時処理
function afOnClickTenpoSelect(vLogonKigyoCd, vKitenbi)
{
	// ウィンドウを閉じる
	afjWinClose();
	
	var kigyoCd
	if (frmKensaku.selKigyo.value=='0') {
		kigyoCd = '';
	} else {
		kigyoCd = frmKensaku.selKigyo.value;
	}
	
	csOpenTenpoSubWin_select('frmKensaku.selTenpo', vLogonKigyoCd,vKitenbi, 0, 2, kigyoCd, '', 12)
}

-->
</script>

<%
	'店舗検索ｳｨﾝﾄﾞｳ
    Call csOpenTenpoSubWin_select
    'クッキー操作処理
	Call csGetCookie
	Call csSetCookie
	'親子セレクトボックス
    Call csChgSecondListValue
    
	'主処理
    Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名		: Sub asMain() 
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
	
	'ｾｯｼｮﾝ値のｾｯﾄ
	aplngKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	apintTenpoCd = CInt(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate = cfSetDatetime()
	
	'DB接続
	If Not cfConnectDatabase() then
		Call csOutputLogTxt(err.number, "asMain(kensaku.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error", "gfr152")
		apintErrCd = 99
		Call asErr_HTML()
		Exit Sub
	End If
	
	'基点日の取得
	Select Case cfGetKijunbi(aplngKigyoCd, apstrKitenbi, False)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "asMain(kensaku.asp):基点日取得ｴﾗｰ(" & err.Description & ")", "Error", "gfr152")
			Call cfCloseDatabase
			apintErrCd = 99
			Call asErrorHTML()
			Exit Sub
		Case SQL_DATA_NONE
			Call cfCloseDatabase
			apintErrCd = 3
			Call asErrorHTML()
			Exit Sub
	End Select
	
	'企業データ取得
	If Not afGetKigyo() Then
		Call asErr_HTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'店舗データ取得
	If Not afGetTenpo() Then
		Call asErr_HTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'小口現金科目を取得
	If Not afGetKamoku() Then
		Call asErr_HTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'HTML作成
	Call asEditHtml
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名　　	: Function afGetKigyo() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True:成功 False:失敗
'*  備考　　　	: 
'*  更新履歴	: 2010/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	
	afGetKigyo = False
	
	'企業配列取得
	Select Case cfGetKigyoE(aplngKigyoCd, apstrKitenbi, 0, apintKigyoDataCnt, aparrKigyoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error","gfr152")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE, SQL_DATA_DEL
			apintErrCd = 3
			Exit Function
	End Select
	
	'全取得企業CDのCSVを生成
	apstrAllKigyoCd = ""
	For xIdx = 0 To apintKigyoDataCnt - 1
		If CLng(Trim(CStr(aparrKigyoDataTbl(0,xIdx)))) > 0 Then
			If apstrAllKigyoCd <> "" Then
				apstrAllKigyoCd = apstrAllKigyoCd & ","
			End If
			apstrAllKigyoCd = apstrAllKigyoCd & CStr(aparrKigyoDataTbl(0,xIdx))
		End If
	Next
	
	'取得企業が存在しない場合エラー
	If apstrAllKigyoCd = "" Then
		apintErrCd = 3
		Exit Function
	End If
	
	afGetKigyo = True
End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名		: Function afGetTenpo() 
'*  版数		: 001
'*  機能概要	: 検索条件の店舗データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
	afGetTenpo = False
	
	'店舗配列取得
	Select Case cfGetTenpoE(aplngKigyoCd, apstrKitenbi, 0, apintTenpoDataCnt, aparrTenpoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗一覧取得ｴﾗｰ(" & err.Description & ")", "Error","gfr152")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE, SQL_DATA_DEL
			apintErrCd = 1
			Exit Function
	End Select
	
	'親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リストカウント JAVA格納配列名
	Call csMoveArray(aparrKigyoDataTbl,cgintFirst)					'配列セット(企業)
	Call csMoveArray(aparrTenpoDataTbl,cgintSecond)					'配列セット(店舗)
	Call csMakeSecondArray(SQL_SUCCESS, apintKigyoDataCnt,2,3,1,2)	'Java配列セット
	
	'正常終了
	afGetTenpo = true
End function
%>

<%
Function afGetKamoku()
'************************************************************************
'*  関数名		: Function afGetKamoku() 
'*  版数		: 001
'*  機能概要	: 対象の小口現金伝票を取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql

	afGetKamoku = False
	
	xSql = ""
	xSql = xSql & "SELECT CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END AS 企業CD"
	xSql = xSql & "     , 科目CD"
	xSql = xSql & "     , 科目名称"
	xSql = xSql & "  FROM M_小口現金科目"
	xSql = xSql & " WHERE 企業CD IN (" & apstrAllKigyoCd & ")"
	xSql = xSql & "   AND 小口区分 = 1"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業CD"
	xSql = xSql & "     , 科目CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintKamokuDataCnt, aparrKamokuDataTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetKamoku(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gfr152")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 2
			Exit Function
	End Select	
	
	'親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valKamoku"								'科目リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtKamoku"									'科目リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntKamoku"								'科目リストカウント JAVA格納配列名
	Call csMoveArray(aparrKigyoDataTbl,cgintFirst)					'配列セット(企業)
	Call csMoveArray(aparrKamokuDataTbl,cgintSecond)				'配列セット(科目)
	Call csMakeSecondArray(SQL_SUCCESS, apintKigyoDataCnt,2,0,1,2)	'Java配列セット
	
	'正常終了
	afGetKamoku = True
End Function
%>

<%
Sub asEditHtml()
'************************************************************************
'*  関数名		: function asEditHtml() 
'*  版数		: 001
'*  機能概要	: HTML作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xintY
	Dim xintM
	Dim xintD
	Dim xstrChgSelTenpo
	Dim xstrChgSelKamoku
	
	xintY = CInt(DatePart("yyyy", Now))
	xintM = CInt(DatePart("m", Now))
	xintD = CInt(DatePart("d", Now))
	
	'セレクトボックス生成処理
	xstrChgSelTenpo  = "csChgSecondListValue(frmKensaku.selTenpo,  frmKensaku.selKigyo.selectedIndex, null, false, true, valTenpo, txtTenpo, cntTenpo);"
	xstrChgSelKamoku = "csChgSecondListValue(frmKensaku.selKamoku, frmKensaku.selKigyo.selectedIndex, null, false, true, valKamoku, txtKamoku, cntKamoku);"

%>
<body onload="asGetCookie();afGetYoubiFr();afGetYoubiTo();<%= xstrChgSelTenpo%><%= xstrChgSelKamoku%>" onunload="afjWinClose();">
<form action="crw.asp" method="POST" name="frmKensaku" target="fraPreview">
	<table border="1" cellspacing="1" cellpadding="0" bordercolor="<%= GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
	<%'購入日From(selFromY, selFromM, selFromD)%>
	<%'購入日To(selToY, selToM, selToD)%>
	<tr>
		<td bgcolor="<%= GF_TABLE_TITLE %>" width="80px">
			<font color="white">購入日</font>
		</td>
		<td bgcolor="<%= GF_TABLE_FIELD %>" colspan="2" width="450px">	
			<%'◆From◆%>
			<select size="1" name="selFromY" style="height:20px; width:55px;" onchange="afGetYoubiFr();">
				<%For xIdx = xintY - 2 To xintY%>
				<option value="<%=xIdx%>" <%If xIdx = xintY Then Response.Write("selected") End If%>><%=xIdx%></option>	
				<%Next%>
			</select>年
			<select size="1" name="selFromM" style="height:20px; width:40px;" onchange="afGetYoubiFr();">
				<%For xIdx = 1 To 12%>
				<option value="<%=xIdx%>" <%If xIdx = xintM Then Response.Write("selected") End If%>><%=xIdx%></option>		
				<%Next%>
			</select>月
			<select size="1" name="selFromD" style="height:20px; width:40px;" onchange="afGetYoubiFr();">
				<%For xIdx = 1 To 31%>
				<option value="<%=xIdx%>" <%If xIdx = xintD Then Response.Write("selected") End If%>><%=xIdx%></option>		
				<%Next%>
			</select>日
			<font id="idYoubiFr"></font>&nbsp;～&nbsp;
			<%'◆To◆%>
			<select size="1" name="selToY" style="height:20px; width:55px;" onchange="afGetYoubiTo();">
				<%For xIdx = xintY - 2 To xintY + 1%>
				<option value="<%=xIdx%>" <%If xIdx = xintY Then Response.Write("selected") End If%>><%=xIdx%></option>	
				<%Next%>
			</select>年 
			<select size="1" name="selToM" style="height:20px; width:40px;" onchange="afGetYoubiTo();">
				<%For xIdx = 1 To 12%>
				<option value="<%=xIdx%>" <%If xIdx = xintM Then Response.Write("selected") End If%>><%=xIdx%></option>		
				<%Next%>
			</select>月
			<select size="1" name="selToD" style="height:20px; width:40px;" onchange="afGetYoubiTo();">
				<%For xIdx = 1 To 31%>
				<option value="<%=xIdx%>" <%If xIdx = xintD Then Response.Write("selected") End If%>><%=xIdx%></option>		
				<%Next%>
			</select>日
			<font id="idYoubiTo"></font>
		</td>
	</tr>
	<%'企業名(selKigyo) - 0:選択無し、その他:選択店舗CD%>
	<tr>		
		<td bgcolor="<%= GF_TABLE_TITLE %>">
			<font color="white">企業名(E)</font>
		</td>
	    <td bgcolor="<%= GF_TABLE_FIELD %>" colspan="2">
			<select name="selKigyo" style="width:100%" onchange="afjWinClose();<%= xstrChgSelTenpo%><%= xstrChgSelKamoku%>">
				<%Call csMakeList(aparrKigyoDataTbl, 0, 1, Null, False, apintKigyoDataCnt)%>
			</select>		     
	    </td>
	</tr>
	<%'店舗名(selTenpo) - NOSELECT:選択無し、その他:選択店舗CD%>
	<tr>
		<td bgcolor="<%= GF_TABLE_TITLE %>">
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<%= GF_TABLE_FIELD %>" width="350px">
			<select name="selTenpo" style="width:100%">
				<option value="NOSELECT" selected>選択無し</option>
			</select>
		</td>
		<td bgcolor="<%= GF_TABLE_FIELD %>" width="100px">
			<input type="button" name="btnSelTenpo" value="店舗選択" style="width:100%;" onclick="afOnClickTenpoSelect(<%=aplngKigyoCd%>,'<%=apstrKitenbi%>');">
		</td>
	</tr>
	<%'科目名(selKamoku) - NOSELECT:選択無し、その他:選択科目CD%>		
	<tr>		
		<td bgcolor="<%= GF_TABLE_TITLE %>">
			<font color="white">科目名</font>
		</td>
	    <td bgcolor="<%= GF_TABLE_FIELD %>" colspan="2">
			<select name="selKamoku" style="width:100%">
				<option value="NOSELECT" selected>選択無し</option>
			</select>		     
	    </td>
	</tr>
	<%'明細出力(hidMeisai) - 0:無し 1:有り%>		
	<tr>		
		<td bgcolor="<%= GF_TABLE_TITLE %>">
			<font color="white">明細出力</font>
		</td>
		<td bgcolor="<%= GF_TABLE_FIELD %>" width="350px">
			<input type="hidden" name="hidMeisai" value="0">
			<input type="radio" name="rdoMeisai" value="0" onclick="frmKensaku.hidMeisai.value=0" checked>無 &nbsp;&nbsp;
			<input type="radio" name="rdoMeisai" value="1" onclick="frmKensaku.hidMeisai.value=1">有
		</td>				
		<td bgcolor="<%= GF_TABLE_FIELD %>" width="100px">
			<input type="button" name="btnReset" value="リセット" style="width:100%;" onclick="reset();asGetCookie();afGetYoubiFr();afGetYoubiTo();afjWinClose();<%= xstrChgSelTenpo%><%= xstrChgSelKamoku%>">
		</td>
	</tr>
	</table>
</form>
</body>
</html>
<%
End Sub
%>


<%
Sub asErr_HTML()
'************************************************************************
'*  関数名		: Sub asErr_HTML() 
'*  版数		: 001
'*  機能概要	: エラーHTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "../gfr150/error.asp?errorCd=<% = apintErrCd%>"
}
-->
</script>
<body OnLoad="GotoError();">
</body>
<%
End Sub
%>

