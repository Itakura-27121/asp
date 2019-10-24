<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku_pop.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 複写検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<html>
<head><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft FrontPage 4.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">
</head>
<%
'▼▼ 変数 ▼▼
Dim aplngEigyoCnt		'営業所ﾃﾞｰﾀ総数
Dim apstrEigyoData()	'営業所ﾃﾞｰﾀ配列
Dim apblnLctnResult		'ﾛｹｰｼｮﾝﾃﾞｰﾀ検索結果
Dim apstrLctnData()		'ﾛｹｰｼｮﾝﾃﾞｰﾀ配列
'▲▲▲▲▲▲▲

	Call asMain()

	'データベース接続解除
	Call cfCloseDatabase


Sub asMain()
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'DB接続
	Call cfConnectDatabase	


	'営業所ﾃﾞｰﾀ取得
	If Not afGetEigyosho() Then
		Exit Sub
	End If
	
	'ﾛｹｰｼｮﾝﾃﾞｰﾀの取得
	If Not afGetLocate() Then
		Exit Sub
	End If
	
	'***** ｺﾝﾎﾞﾎﾞｯｸｽ作成 *****
	Call csMoveArray(apstrEigyoData,cgintFirst)						'配列セット(営業所)
	cgstrSecondValueNm	= "valLocate"								'名称リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtLocate"								'名称リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntLocate"								'名称リスト店舗毎カウント JAVA格納配列名
	Call csMoveArray(apstrLctnData,cgintSecond)						'配列セット(ﾛｹｰｼｮﾝ)
	Call csMakeSecondArray(apblnLctnResult,aplngEigyoCnt,0,0,1,2)	'Java配列セット
	Call csResetSel
	'関数呼出
	Call csChgSecondListValue()
	Call csChgThirdListValue()
	
	'HTML文作成
	Call asEditHtml()

End Sub

Function afGetEigyosho()
'************************************************************************
'*  関数名      : Function afGetEigyosho()
'*  版数        : 001
'*  機能概要    : 営業所ﾃﾞｰﾀを取得
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        :
'*  更新履歴　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xResult

	afGetEigyosho = false
	
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 営業所CD"
	xSql = xSql & ",営業所略称"
	xSql = xSql & " FROM M_仕入先営業所"
	xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
	If Session("Wk_BrcCd") <> 0 Then
		'営業所CDﾛｸﾞｲﾝ時は,自営業所CD以外を取得
		xSql = xSql & " AND 営業所CD <> " & Session("Wk_BrcCd")
	End If
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT"
	xSql = xSql & " 0 AS 営業所CD"
	xSql = xSql & ",'設定なし' AS 営業所略称"
	xSql = xSql & " ORDER BY 営業所CD"
	'***** ﾃﾞｰﾀ取得 *****
	xResult = cfMkArraySearchData(xSql,aplngEigyoCnt,apstrEigyoData,false)
	Select Case xResult
		Case SQL_NG
		'エラー
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			Call asErrorHTML(1)
			Exit Function
	Case SQL_SUCCESS

	End Select
	
	afGetEigyosho = True
	
End Function

Function afGetLocate()
'************************************************************************
'*  関数名      : Function afGetLocate()
'*  版数        : 001
'*  機能概要    : ﾛｹｰｼｮﾝﾃﾞｰﾀの取得
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        :
'*  更新履歴　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt

	afGetLocate= false
	
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " 営業所CD"
	xSql = xSql & ",棚番"
	xSql = xSql & ",ﾛｹｰｼｮﾝ名称"
	xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
	If Session("Wk_BrcCd") <> 0 Then
		'営業所CDﾛｸﾞｲﾝ時は,自営業所CD以外を取得
		xSql = xSql & " AND 営業所CD <> " & Session("Wk_BrcCd")
	End If
	xSql = xSql & " ORDER BY 営業所CD,表示順,棚番"
	'***** ﾃﾞｰﾀ取得 *****
	apblnLctnResult = cfMkArraySearchData(xSql,xCnt,apstrLctnData,false)
	Select Case apblnLctnResult
		Case SQL_NG
		'ｴﾗｰ
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asErrorHTML(2)
			Exit Function
		Case SQL_SUCCESS
		
	End Select
	
	afGetLocate = True
	
End Function

Sub asEditHtml()
'************************************************************************
'*  関数名　　　: Sub asEditHtml() 
'*  版数　　　　: 001
'*  機能概要　　: HTML文作成
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xIdx
%>
<script Language="JavaScript">
<!--
//入力ﾁｪｯｸ
function afChkTxt(){
	//ﾛｹｰｼｮﾝの存在ﾁｪｯｸ
	if (frmPopKensaku.selLocation.value==''){
		alert("複写元のロケーションデータが存在しません");
		return false;
	}
	//SQLチェック
	<% csChkSQL "document.frmPopKensaku.txtLocation" %>
	//桁数チェック
	<% csChkLength "document.frmPopKensaku.txtLocation","30" %>
	return true;
}
-->
</script>

<body onload="csChgSecondListValue(frmPopKensaku.selLocation,frmPopKensaku.selEigyosho.selectedIndex,null,false,false,
 valLocate,txtLocate,cntLocate);">
<form action="meisai_pop.asp" method="POST" name="frmPopKensaku" target="fraPopMeisai" onsubmit="return false">
	<!--複写登録ヘッダ-->
	<table border="1" cellspacing="1" cellpadding="0" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>"
	 bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>"
	  align="center">
	<tr>
		<td nowrap width="80px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">複写元条件</font>
		</td>
		<td nowrap width="80px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">営業所</font>
		</td>
		<!-- 営業所ｾﾚｸﾄﾎﾞｯｸｽ -->
		<td nowrap width="200px" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<select name="selEigyosho" style="width:200px"
			 onchange="csChgSecondListValue(frmPopKensaku.selLocation,frmPopKensaku.selEigyosho.selectedIndex,
			null,false,false,valLocate,txtLocate,cntLocate);">
			<%For xIdx = 0 To Ubound(apstrEigyoData,2) %>
				<option value="<%=apstrEigyoData(0,xIdx) %>"><%=apstrEigyoData(1,xIdx)%></option>
			<%Next %>
			</select>
		</td>
		<td nowrap width="70px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">ロケーション</font>
		</td>
		<!-- ﾛｹｰｼｮﾝｾﾚｸﾄﾎﾞｯｸｽ -->
		<td nowrap width="200px" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<select name="selLocation" style="width:200px">
			</select>
		</td>
	</tr>
	<tr>
		<td nowrap width="80px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">複写先条件</font>
		</td>	
		<!--ﾛｹｰｼｮﾝ名称-->
		<td nowrap width="80px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">ロケーション</font>
		</td>
		<td nowrap colspan=3 bgcolor="<%=MASTER_TABLE_FIELD %>" height="10px">
			＊<input type="text" name="txtLocation" style="height:18px; width:220px;">＊
			&nbsp;&nbsp;&nbsp;
			
			<input type="button" value="検索" id=btnSearch name=btnSearch style="width:70px" 
			 onclick="if(afChkTxt()){btnSearch.disabled=true;frmPopKensaku.submit();};">
			&nbsp;&nbsp
			<input type="button" value="閉じる" id=btnClose  name=btnClose  style="width:70px" 
			 onclick="if (confirm('複写登録画面を終了します。よろしいですか？')==true){top.window.close();}">
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidPhase" value ="0">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(xMsgCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ＆終了時HTML文作成
'*  引数　　　: xMsgCd:ﾒｯｾｰｼﾞｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xErrMsg  'ｴﾗｰﾒｯｾｰｼﾞ
	
	'エラー分別
	Select Case xMsgCd
		Case SQL_DATA_NONE
			xErrMsg = "検索データはありませんでした"
		Case SQL_NG
			xErrMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
		Case 1
			xErrMsg = "営業所マスタ関連に必要なデータが存在しませんでした"
		Case 2
			xErrMsg = "ロケーションマスタ関連に必要なデータが存在しませんでした"
		Case 99
			xErrMsg = "複写登録が終了しました"
	End Select
'HTML作成
%>
	
<body>
<form id=form1 name=form1>
<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><%=xErrMsg%><strong></font>
		</td>
	</tr>
	</table>
</center>
</form>
</body>
</html>
<%
End Sub
%>
