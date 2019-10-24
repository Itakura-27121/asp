<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
'▼▼ 変数 ▼▼
Dim apintPhase		'ﾌｪｰｽﾞ
Dim apstrEigyouTbl()'営業所名ﾘｽﾄ
'** 画面項目 **
Dim aplngEigyouCd	'営業所CD
Dim apstrEigyoName	'営業所名称
Dim aplngLocatNo	'ﾛｹｰｼｮﾝ番号
Dim apstrLocatName	'ﾛｹｰｼｮﾝ名称
Dim aplngHyoujiJun	'表示順
'▲▲▲▲▲▲▲


	'メイン
	Call asMain


Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'データベース接続
	If Not cfConnectDatabase() then
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
	'引継項目ｾｯﾄ
	aplngEigyouCd	= Request("hidEigyouCd")	'営業所CD
	apstrEigyoName	= Request("hidEigyoName")	'営業所名称
	aplngLocatNo	= Request("hidLocatNo")		'ﾛｹｰｼｮﾝ番号
	apstrLocatName	= Request("hidLocatName")	'ﾛｹｰｼｮﾝ名称
	aplngHyoujiJun	= Request("hidHyoujiJun")	'表示順
	
	'ﾌｪｰｽﾞ設定
	apintPhase = Request("hidPhase")
		
	Select Case apintPhase
		Case 0
		'明細表示
			'ﾃﾞｰﾀ取得
			If Not afGetMeisaiData() Then Exit Sub

			'更新HTML表示
			Call asMeisaiHTML
		Case 1
		'更新キャンセル時表示
			'更新HTML表示
			Call asMeisaiHTML
			
		Case 2
		'新規登録
			'営業所検索
			If Not afGetEigyoName() Then Exit Sub

			'新規HTML表示
			Call asShinkiHTML
		Case 3
		'登録キャンセル時時表示
			'営業所検索
			If Not afGetEigyoName() Then Exit Sub

			'新規HTML表示
			Call asShinkiHTML
			
		Case 4
		'複写登録
			'営業所検索
			If Not afGetEigyoName() Then Exit Sub

			'新規HTML表示
			Call asShinkiHTML

		Case 7
		'ﾃﾞｰﾀ登録処理
			If Not afTourokuData() Then
				Call cfCloseDatabase
				Exit Sub
			End If
		Case 8
		'ﾃﾞｰﾀ更新処理
			If Not afKoushinData() Then
				Call cfCloseDatabase
				Exit Sub
			End If
		Case 9
		'ﾃﾞｰﾀ削除処理
			If Not afDeleteData() Then
				Call cfCloseDatabase
				Exit Sub
			End If
	End Select
	
	
End Sub
%>

<%
Function afGetMeisaiData()
'************************************************************************
'*  関数名　　: Function afGetMeisaiData()
'*  版数　　　: 001
'*  機能概要　: 明細表示時のﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetMeisaiData = False

	'***** SQL文作成 *****
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " M_ﾛｹｰｼｮﾝ.営業所CD"
	xSql = xSql & ",CASE WHEN M_ﾛｹｰｼｮﾝ.営業所CD<>0 THEN M_仕入先営業所.営業所略称"
	xSql = xSql &                                " ELSE '設定なし' END AS 営業所略称"
	xSql = xSql & ",M_ﾛｹｰｼｮﾝ.棚番"
	xSql = xSql & ",M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称"
	xSql = xSql & ",M_ﾛｹｰｼｮﾝ.表示順"
	xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " LEFT JOIN M_仕入先営業所"
	xSql = xSql & " ON M_ﾛｹｰｼｮﾝ.仕入先CD = M_仕入先営業所.仕入先CD"
	xSql = xSql & " AND M_ﾛｹｰｼｮﾝ.営業所CD = M_仕入先営業所.営業所CD"
	xSql = xSql & " WHERE M_ﾛｹｰｼｮﾝ.仕入先CD = " & Clng(Session("wk_ComCD"))
	xSql = xSql & " AND   M_ﾛｹｰｼｮﾝ.営業所CD = " & Request("hidEigyouCd")
	xSql = xSql & " AND   M_ﾛｹｰｼｮﾝ.棚番 = " & Request("hidLocatNo")
	'***** 検索データの取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,xData,True)
		Case SQL_NG
		'エラー時の処理
			Call csOutputLogTxt(err.number, "afGetMeisaiData(list.asp):" & err.Description, "Error","gmfh30")
			Call asDisplayMsg(SQL_NG)
			Exit Function
		
		Case SQL_DATA_NONE
		'データ無し処理
			Call asDisplayMsg(SQL_DATA_NONE)
			Exit Function

		Case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			Call asDisplayMsg(SQL_DATA_DEL)
			Exit Function
	End Select
	
	'***** 表示項目のｾｯﾄ *****
	aplngEigyouCd  = xData(0,0)'営業所CD
	apstrEigyoName = xData(1,0)'営業所名称
	aplngLocatNo   = xData(2,0)'ﾛｹｰｼｮﾝ番号
	apstrLocatName = xData(3,0)'ﾛｹｰｼｮﾝ名称
	aplngHyoujiJun = xData(4,0)'表示順
	
	afGetMeisaiData = True

End Function
%>

<%
Function afGetEigyoName()
'************************************************************************
'*  関数名　　: Function afGetEigyoName()
'*  版数　　　: 001
'*  機能概要　: 営業所ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt

	afGetEigyoName = False
	
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT 営業所CD, 営業所略称"
	xSql = xSql & " FROM M_仕入先営業所"
	xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
	If Session("Wk_BrcCd") <> "0" Then
		xSql = xSql & "AND 営業所CD = " & Clng(Session("Wk_BrcCd"))
	Else
		xSql = xSql & " UNION SELECT 0, '設定なし'"
	End If
	xSql = xSql & " ORDER BY 営業所CD"
	'***** ﾃﾞｰﾀ取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,apstrEigyouTbl,false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetEigyoName(list.asp):" & err.Description, "Error","gmfh30")
			Call asErrorHTML(SQL_NG)
			Exit function
	End Select
	
	'新規作成画面時、初期値の営業所CDは最小営業所CD
	If apintPhase = 2 Then
		aplngEigyouCd = apstrEigyouTbl(0,0)
		apstrEigyoName = apstrEigyouTbl(1,0)
	End If
	
	afGetEigyoName = True	

End Function
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


//ﾃﾞｰﾀｾｯﾄ(jMode:0→更新 , jMode:1→新規・複写)
function asSetData(jMode){
	if (jMode==1){
		document.frmKakunin.hidEigyouCd.value = document.frmKakunin.selEigyoCd.options[frmKakunin.selEigyoCd.selectedIndex].value;
		document.frmKakunin.hidEigyoName.value = document.frmKakunin.selEigyoCd.options[frmKakunin.selEigyoCd.selectedIndex].text;
		document.frmKakunin.hidLocatNo.value = document.frmKakunin.txtLocatNo.value;
	}
	document.frmKakunin.hidLocatName.value = document.frmKakunin.txtLocatName.value;
	document.frmKakunin.hidHyoujiJun.value = document.frmKakunin.txtHyoujiJun.value;
}

//ﾃﾞｰﾀﾁｪｯｸ(jMode:0→更新 , jMode:1→新規・複写)
function afChkData(jMode)
{
	if (jMode==1){
	//ﾛｹｰｼｮﾝ番号
		if (afChkStrBlk(document.frmKakunin.txtLocatNo,"ロケーション番号",4,true,true,true)==false){return false};
		//ｾﾞﾛ以下は登録不可
		if (document.frmKakunin.txtLocatNo.value < 1){
			alert('1以上の数値を入力してください');
			document.frmKakunin.txtLocatNo.focus();
			return false;
		}
	}
//ﾛｹｰｼｮﾝ名称
	if (afChkStrBlk(document.frmKakunin.txtLocatName,"ロケーション名称",20,true)==false){return false};
//表示順
	if (afChkStrBlk(document.frmKakunin.txtHyoujiJun,"表示順",4,false,true,true)==false){return false};

	return true;
}

//文字チェック
// apCtlNm:ﾁｪｯｸ項目 , agstrMsg:ｴﾗｰ時表示項目名 , aglngKeta:ﾁｪｯｸ桁数
// apblnBlk:ﾌﾞﾗﾝｸﾁｪｯｸ , apblnZen:全角→半角ｾｯﾄ , apblnNum:数値ﾁｪｯｸ
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnZen,apblnNum)
{
	if (apblnZen==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnNum==true){
		if (csFuncIsNumeric(apCtlNm)==false){return false};				//全角チェック
		}
}

<% call csFuncToHankaku %>
<% call csFuncChkSQL %>
<% call csFuncIsBlank %>
<% call csFuncChkLength %>
<% call csFuncIsNumeric %>

//-->
</script>
<%
End Sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xHyoujiJun


'***** HTML作成 *****

	'ﾍｯﾀﾞｰ呼出し
	Call asHTML_HEADDER
	
	'表示順のｾｯﾄ
	If Cstr(aplngHyoujiJun) = "9999" Then
		xHyoujiJun = ""
	Else
		xHyoujiJun = aplngHyoujiJun
	End If
	
%>
<body onLoad="frmKakunin.txtLocatName.focus();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">			
		<form action="kakunin.asp" method="post" name="frmKakunin" target="_self" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table width="400px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0"
			 bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
			<tr>
				<td nowrap width="90px" height="26px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">営業所名</font>
				</td>
				<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
					<%=apstrEigyoName%>
					<input type="hidden" name="hidEigyouCd" value="<%=aplngEigyouCd%>" style="height:22px; width:220px" maxlength="20">
					<input type="hidden" name="hidEigyoName" value="<%=apstrEigyoName%>" style="height:22px; width:220px" maxlength="20">
				</td>
			</tr>				
			<tr>
				<td nowrap height="26px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">ロケーション番号</font>
				</td>
				<td nowrap width="280px" nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
					&nbsp;<%=aplngLocatNo%>
					<input type="hidden" name="hidLocatNo" value="<%=aplngLocatNo%>">
				</td>
			</tr>
			<tr>
				<td nowrap height="26px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">ロケーション名称</font>
				</td>
				<td nowrap height="26px" bgcolor="<%=MASTER_TABLE_FIELD%>">
					<input type="text" name="txtLocatName" value="<%=apstrLocatName%>" style="height:22px; width:220px" maxlength="20">
					<input type="hidden" name="hidLocatName" value="<%=apstrLocatName%>">
					<img src="../../common/images/necessary.gif" width="41" height="17">
				</td>
			</tr>
			<tr>
				<td nowrap height="26px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">表示順</font>
				</td>
				<td nowrap height="26px" bgcolor="<%=MASTER_TABLE_FIELD%>">
					<input type="text" name="txtHyoujiJun" value="<%=xHyoujiJun%>" style="height:22px; width:220px" maxlength="20">
					<input type="hidden" name="hidHyoujiJun" value="<%=xHyoujiJun%>">
				</td>
			</tr>
			</table>
			<p>
			<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
			<tr>
				<td>
					<input type="button" value="更新" name="txt" style="height: 25px; width: 110px"
					 onclick="if (afChkData(0)){frmKakunin.hidPhase.value=8;asSetData(0);frmKakunin.submit();}" id="btnTouroku" name="btnTouroku">
				</td>
				<td>
					<input type="button" value="入力リセット" style="height: 25px; width: 110px" onclick="reset();" id="btnReset" name="btnReset">
				</td>
				<td>
					<input type="button" value="削除" style="height: 25px; width: 110px"  
					onclick="frmKakunin.hidPhase.value=9;frmKakunin.submit();" id="button2" name="btnDelete">
				</td>
				<td align="center">
					<input type="button" value="複写登録" style="height: 25px; width: 110px" id="button2" name="btnCopyAdd"
					 onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();">
				</td>
			</table>
		</form>
		</td>
		</tr>
	</table>
</body>
</html>

<%
End Sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xIdx

'***** HTML作成 *****

	'ﾍｯﾀﾞｰ呼出し
	Call asHTML_HEADDER
	
%>
<body OnLoad="frmKakunin.txtLocatNo.focus();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">			
		<form action="kakunin.asp" method="post" name="frmKakunin" target="_self" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table width="400px" height="26px" align="center" border="1" cellspacing="0" cellpadding="0"
			 bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
			<tr>
				<td nowrap  width="90px" height="26px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">営業所名</font>
				</td>
				<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
					<select size="1" name="selEigyoCd" style="height:20px; width:220px">
					<%For xIdx = 0 To Ubound(apstrEigyouTbl,2)
						If Clng(apstrEigyouTbl(0,xIdx)) = Clng(aplngEigyouCd) Then %>
							<option value="<%=apstrEigyouTbl(0,xIdx)%>" selected ><%=apstrEigyouTbl(1,xIdx)%></option>
						<%Else%>
							<option value="<%=apstrEigyouTbl(0,xIdx)%>"><%=apstrEigyouTbl(1,xIdx)%></option>
						<%End If
					Next%>	
					</select>
					<input type="hidden" name="hidEigyouCd" value="<%=aplngEigyouCd%>">
					<input type="hidden" name="hidEigyoName" value="<%=apstrEigyoName%>">
				</td>
			</tr>
			<tr>
				<td nowrap height="26px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">ロケーション番号</font>
				</td>
				<td nowrap width="280px" bgcolor="<%=MASTER_TABLE_FIELD%>">
					<input maxlength="4" type="text" name="txtLocatNo" value="<%=aplngLocatNo%>" style="height:22px; width:50px; text-align:right">
					<img src="../../common/images/necessary.gif" width="41" height="17">
				</td>
				<input type="hidden" name="hidLocatNo" value="<%=aplngLocatNo%>">
			</tr>
			<tr>
				<td nowrap height="26px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">ロケーション名称</font>
				</td>
				<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
					<input maxlength="20" name="txtLocatName" value="<%=apstrLocatName%>" style="height:22px; width:220px">
					<img src="../../common/images/necessary.gif" width="41" height="17">
				</td>
				<input type="hidden" name="hidLocatName" value="<%=apstrLocatName%>">
			</tr>
			<tr>
				<td nowrap height="26px" bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color="white">表示順</font>
				</td>
				<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
					<input maxlength="20" name="txtHyoujiJun" value="<%=aplngHyoujiJun%>" style="height:22px; width:220px">
				</td>
				<input type="hidden" name="hidHyoujiJun" value="<%=aplngHyoujiJun%>">
			</tr>
			</table>
			<p>
			<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
			<tr align="center">
				<td>
					<input type="button" value="登録" id="button1" name="button1" style="height:25px; width:110px"
					 onclick="if(afChkData(1)){frmKakunin.hidPhase.value=7;asSetData(1);frmKakunin.submit();}">
				</td>
				<td>
					<input type="button" value="入力リセット" style="height: 25px; width: 110px" onclick="reset();" id="reset1" name="reset1">
				</td>
			</tr>
			</table>
		</form>
		</td>
		</tr>
	</table>
</body>
</html>

<%
End sub
%>

<%
Function afTourokuData()
'************************************************************************
'*  関数名　　: Function afTourokuData()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ登録処理
'*  引数　　　: 無し
'*  戻り値　　: True:登録成功 / False:登録失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xRecCnt
Dim xData()
Dim xHyoujiJun

On Error Resume Next

	afTourokuData = False
	
	'表示順の再ｾｯﾄ
	If Request("hidHyoujiJun") = "" Then
		xHyoujiJun = 9999
	Else
		xHyoujiJun = Request("hidHyoujiJun")
	End If
	
	'***** ﾃﾞｰﾀﾁｪｯｸ *****
	xSql = ""
	xSql = xSql & " SELECT 仕入先CD"
	xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " WHERE 仕入先CD =" & Clng(Session("wk_ComCD")) 
	xSql = xSql & " AND   営業所CD =" & Request("hidEigyouCd")
	xSql = xSql & " AND   棚番 =" & Request("hidLocatNo")
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
		'ｴﾗｰ時の処理
			Call csOutputLogTxt(err.number, "afTourokuData(meisai.asp):" & err.Description, "Error","gmfh30")
			Call asDisplayMsg(SQL_NG)
			Exit Function
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ重複
			Call asDisplayMsg(11)
			Exit Function
	End Select

	'***** 登録処理 *****
	xSql = ""
	xSql = xSql & " INSERT INTO M_ﾛｹｰｼｮﾝ(" 
	xSql = xSql & " 仕入先CD"
	xSql = xSql & ",営業所CD"
	xSql = xSql & ",棚番"
	xSql = xSql & ",ﾛｹｰｼｮﾝ名称"
	xSql = xSql & ",表示順"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付"
	xSql = xSql & ")VALUES"
	xSql = xSql & "("  & Clng(Session("wk_ComCD"))
	xSql = xSql & ","  & aplngEigyouCd
	xSql = xSql & ","  & aplngLocatNo
	xSql = xSql & ",'" & apstrLocatName & "'"
	xSql = xSql & ","  & xHyoujiJun
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'" & cfSetdatetime() & "'"
	xSql = xSql & ")"
	objConn.execute xSql,xRecCnt
	If err <> 0 Then
	'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afTourokuData(meisai.asp):" & err.Description, "Error","gmfh30")
		Call asDisplayMsg(91)
		Exit Function
	Else
	'登録終了
		Call csInsLog(0,xSql,xRecCnt,err.number,err.Description,False)
		Call asDisplayMsg(1)
	End If

	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	Call cfCloseDatabase

	afTourokuData = True
	
End Function
%>

<%
Function afKoushinData()
'************************************************************************
'*  関数名　　: Function afKoushinData()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新処理
'*  引数　　　: 無し
'*  戻り値　　: True:更新成功 / False:更新失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xRecCnt
Dim xData()
Dim xHyoujiJun

On Error Resume Next

	afKoushinData = False

	'表示順の再ｾｯﾄ
	If Request("hidHyoujiJun") = "" Then
		xHyoujiJun = 9999
	Else
		xHyoujiJun = Request("hidHyoujiJun")
	End If

	'***** ﾃﾞｰﾀﾁｪｯｸ *****
	xSql = ""
	xSql = xSql & " SELECT 仕入先CD"
	xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " WHERE 仕入先CD =" & Clng(Session("wk_ComCD")) 
	xSql = xSql & " AND   営業所CD =" & aplngEigyouCd
	xSql = xSql & " AND   棚番 =" & aplngLocatNo
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
		'ｴﾗｰ時の処理
			Call csOutputLogTxt(err.number, "afKoushinData(meisai.asp):" & err.Description, "Error","gmfh30")
			Call asDisplayMsg(SQL_NG)
			Exit Function
		Case SQL_SUCCESS
		Case Else
		'ﾃﾞｰﾀ無し処理
			Call asDisplayMsg(12)
			Exit Function
	End Select
	
	'***** 更新処理 *****
	xSql = ""
	xSql = xSql & " UPDATE M_ﾛｹｰｼｮﾝ SET"
	xSql = xSql & " ﾛｹｰｼｮﾝ名称 = '" & apstrLocatName & "'"
	xSql = xSql & ",表示順 = " & xHyoujiJun
	xSql = xSql & ",ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & ",更新日付 = '" & cfSetdatetime() & "'"
	xSql = xSql & " WHERE 仕入先CD = "  & Clng(Session("wk_ComCD"))
	xSql = xSql & " AND   営業所CD = "  & aplngEigyouCd
	xSql = xSql & " AND   棚番 = "  & aplngLocatNo

	objConn.execute xSql,xRecCnt
	If err <> 0 Then
	'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afKoushinData(meisai.asp):" & err.Description, "Error","gmfh30")
		Call asDisplayMsg(92)
		Exit Function
	Else
	'登録終了
		Call csInsLog(0,xSql,xRecCnt,err.number,err.Description,False)
		Call asDisplayMsg(2)
	End If

	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	Call cfCloseDatabase

	afKoushinData = True
	
End Function
%>

<%
Function afDeleteData()
'************************************************************************
'*  関数名　　: Function afDeleteData()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ削除処理
'*  引数　　　: 無し
'*  戻り値　　: True:削除成功 / False:削除失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xRecCnt
Dim xData()

On Error Resume Next

	afDeleteData = False

	'***** ﾃﾞｰﾀﾁｪｯｸ *****
	xSql = ""
	xSql = xSql & " SELECT 仕入先CD"
	xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " WHERE 仕入先CD =" & Clng(Session("wk_ComCD")) 
	xSql = xSql & " AND   営業所CD =" & aplngEigyouCd
	xSql = xSql & " AND   棚番 =" & aplngLocatNo
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
		'ｴﾗｰ時の処理
			Call csOutputLogTxt(err.number, "afDeleteData(meisai.asp):" & err.Description, "Error","gmfh30")
			Call asDisplayMsg(SQL_NG)
			Exit Function
		Case SQL_SUCCESS
		Case Else
		'ﾃﾞｰﾀ無し処理
			Call asDisplayMsg(12)
			Exit Function
	End Select
	
	'***** 削除処理 *****
	xSql = ""
	xSql = xSql & " DELETE FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " WHERE 仕入先CD = "  & Clng(Session("wk_ComCD"))
	xSql = xSql & " AND   営業所CD = "  & aplngEigyouCd
	xSql = xSql & " AND   棚番 = "  & aplngLocatNo

	objConn.execute xSql,xRecCnt
	If err <> 0 Then
	'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afDeleteData(meisai.asp):" & err.Description, "Error","gmfh30")
		Call asDisplayMsg(93)
		Exit Function
	Else
	'登録終了
		Call csInsLog(0,xSql,xRecCnt,err.number,err.Description,False)
		Call asDisplayMsg(3)
	End If

	'ﾃﾞｰﾀﾍﾞｰｽ接続解除
	Call cfCloseDatabase

	afDeleteData = True
	
End Function
%>

<%
Sub asDisplayMsg(xMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/05 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xMsg

	Select Case xMsgCd
		Case 1
			xMsg = "登録が終了しました"
		Case 2
			xMsg = "更新が終了しました"
		Case 3
			xMsg = "削除が終了しました"
			
		Case 11
			xMsg = "ロケーション番号「" & aplngLocatNo & "」はすでに登録済みです"
		Case 12,SQL_DATA_NONE,SQL_DATA_DEL
			xMsg = "ロケーション番号「" & aplngLocatNo & "」は、他のユーザにより<br>すでにデータが削除されています"
	
		Case 91
			xMsg = "登録に失敗しました"
		Case 92
			xMsg = "更新に失敗しました"
		Case 93
			xMsg = "削除に失敗しました"
			
		Case 99
			xMsg = "データベース接続に失敗しました。"
		Case SQL_NG
			xMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください" 		
	End Select	
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">
</head>

<body>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td nowrap align="center">
				<center>
				<font color="red"><strong><%=xMsg%></strong></font>
			<%If xMsgCd = 11 Then%>
				<form action="meisai.asp" method="post" target="_self" name="fraBackMeisai">
					<input type="hidden" name="hidPhase"		value="3">
					<input type="hidden" name="hidEigyouCd"		value="<%=aplngEigyouCd%>">
					<input type="hidden" name="hidEigyoName"	value="<%=apstrEigyoName%>">
					<input type="hidden" name="hidLocatNo"		value="<%=aplngLocatNo%>">
					<input type="hidden" name="hidLocatName"	value="<%=apstrLocatName%>">
					<input type="hidden" name="hidHyoujiJun"	value="<%=aplngHyoujiJun%>">
					<input type="submit" value="戻る" style="height: 25px; width: 110px" name="btnBack">
				</form>
			<%End If%>
				</center>
			</td>
		</tr>
	</table>
</body>

</html>

<% 
End Sub
%>