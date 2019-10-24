<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<!--#INCLUDE FILE="vbscript.asp" -->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim apintKensu				'検索結果の1ページ表示件数
Dim apintSerchHoukou		'検索方向
Dim apintRecNum				'レコードナンバー

Dim apPhaseFlg

Dim aplngTotalCnt			'検索データ総数
Dim apstrMstData()			'検索結果データ
Dim apResult				'検索結果フラグ

Dim apSakuseiTime			'作成時間
Dim aplngKigyoCd			'企業CD
Dim	aplngGyotaiCd			'業態CD
Dim	aplngTenpoCd			'店舗CD

Dim apStrShiyoBun			'検索条件
Dim aplngSiireSakiCd		'仕入先名
Dim aplngDaiBunruiCd		'大分類名
Dim aplngTyuBunruiCd		'中分類名
Dim	apStrCdFrom				'コードFrom
Dim	apStrCdTo				'コードTo
Dim	apStrName				'名称
Dim apStrTaisho				'対象
Dim apStrChange				'計算単位不一致

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>

<script Language="JavaScript">
<!--
history.forward(); //ブラウザの戻るボタンを無効化

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.document.imgKousin.src="../images/koushin.gif";
	parent.fraCommand.document.imgKousin.disabled=false;
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.document.imgKousin.src="../images/koushin_disable.gif";
	parent.fraCommand.document.imgKousin.disabled=true;
}

//-->
</script>

<%	'メイン
	call asMain

sub asMain()
'************************************************************************
'*  関数名　　: Sub Main() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if not(cfConnectDatabase) then
		call asErrorHTML_DATA(99)
		exit sub
	end if
	
	'変数にセット
	Call asDataSet
			
	Select Case apPhaseFlg
		Case 1
			'明細表示
			Call asGetData
		Case 2
			'明細ページの移動
			If (afWk_Koushin) Then
				Call asEditMeisai
			End If
		Case 3
			'マスタ更新処理
			If (afWk_Koushin) Then
				If (afKoushin) Then
					Call asEditEndHTML
				End If
			End If
	End Select

	'データベース接続解除
	Call cfCloseDatabase
End sub
%>

<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 001
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************
	
	'作成時間
	if Request("hidSakuseiTime") = "" Then
		apSakuseiTime = cfSetDatetime() 
	Else
		apSakuseiTime = Request("hidSakuseiTime")
	End If
	
	'ﾌｪｲｽﾞ
	apPhaseFlg = Request("hidPhaseFlg")
	
	'ﾚｺｰﾄﾞ開始位置
	apintRecNum = Request("hidRcdNumber")
	
	'1：次のデータ　2：前のデータ
	apintSerchHoukou = Request("hidKensakuHoukou")
	
	'企業コード
	aplngKigyoCd = Session("wk_ComCD")
	
	'表示件数
	apintKensu = Request("selHyoujiKensuList")
	
	'検索条件
	apStrShiyoBun = Request("ChkUsed")
	
	'仕入先名
	aplngSiireSakiCd = Request("selShiiresakiList")
	
	'大分類名
	aplngDaiBunruiCd = Request("selDaiBunrui")

	'中分類名
	aplngTyuBunruiCd = Request("selTyuBunrui")

	'コードFrom
	apStrCdFrom = Request("txtFrom")
	
	'コードTo
	apStrCdTo = Request("txtTo")
	
	'名称
	apStrName = Request("txtName")
	
	'対象
	apStrTaisho = Request("radTaisho")
	
	'対象
	apStrChange = Request("chkChange")
	
	
End sub
%>

<%
function afWk_Koushin
'************************************************************************
'*  関数名　　: afKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************
	Dim xTemp
	Dim xKigyoShokuzaiCd
	Dim xGyoshaShokuzaiCd
	Dim xKcal
	Dim xKanzanKesu
	Dim xIdx
	Dim xJdx
	Dim aplngRecCnt

	On Error Resume Next
	afWk_Koushin=false

	objConn.BeginTrans

	' 企業食材CD文字列を作成
	xKigyoShokuzaiCd = Split(Request("hidKigyoShokuzaiCd"), ",")
	xGyoshaShokuzaiCd = Split(Request("hidGyoshaShokuzaiCd"), ",")

	xKcal = Split(Request("txtHenkanBairitu"), ",")
	
	'明細データ１件かつ変換倍率がNULLのとき
	If (UBound(xKigyoShokuzaiCd) = 0 AND Request("txtHenkanBairitu") = "") Then
	
		xStr = " UPDATE WM_FDB栄養成分単位変換 "
		xStr = xStr & " SET 変換倍率 = NULL"
		xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
		xStr = xStr & " AND 企業食材CD = '" & Trim(CStr(xKigyoShokuzaiCd(xJdx))) & "'"
		xStr = xStr & " AND 業者食材CD = '" & Trim(CStr(xGyoshaShokuzaiCd(xJdx))) & "'"
		xStr = xStr & " AND SESSIONID = '" & Session.SessionID & "'"
		xStr = xStr & " AND 作成日時 = '" & apSakuseiTime & "'"
							
		objConn.execute xStr, aplngRecCnt
		If err <> 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(Err.Number,"afWk_Koushin(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "fmf150")
			objConn.RollbackTrans
			Call asErrorHTML_DATA(SQL_NG)
			Exit Function
		End If
	Else
		'WM_FDB栄養成分単位変換にデータ登録
		For xJdx = 0 To UBound(xKigyoShokuzaiCd)

			If Trim(xKcal(xJdx)) = "" Then
				xKcal(xJdx) = "NULL"
			End If
		
			xStr = " UPDATE WM_FDB栄養成分単位変換 "
			xStr = xStr & " SET 変換倍率 = " & xKcal(xJdx)
			xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
			xStr = xStr & " AND 企業食材CD = '" & Trim(CStr(xKigyoShokuzaiCd(xJdx))) & "'"
			xStr = xStr & " AND 業者食材CD = '" & Trim(CStr(xGyoshaShokuzaiCd(xJdx))) & "'"
			xStr = xStr & " AND SESSIONID = '" & Session.SessionID & "'"
			xStr = xStr & " AND 作成日時 = '" & apSakuseiTime & "'"

			objConn.execute xStr, aplngRecCnt
			If err <> 0 Then
				'ｴﾗｰﾛｸﾞ
				Call csOutputLogTxt(Err.Number,"afWk_Koushin(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "fmf150")
				objConn.RollbackTrans
				Call asErrorHTML_DATA(SQL_NG)
				Exit Function
			End If
		Next
	End If
	objConn.CommitTrans
	afWk_Koushin=true
	
end function
%>

<%
Function afKoushin()
'************************************************************************
'*  関数名　　: afKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************
	Dim xTemp
	Dim xKigyoShokuzaiCd
	Dim xGyoshaShokuzaiCd
	Dim xKcal
	Dim xKanzanKesu
	Dim xIdx
	Dim xJdx
	Dim aplngRecCnt
	Dim apintTyori
	Dim apintYusen

	On Error Resume Next
	
	afKoushin=false

	objConn.BeginTrans
	'■Delete■
	xStr =		  " DELETE M_FDB栄養成分単位変換 FROM M_FDB栄養成分単位変換 "
	xStr = xStr & " left join WM_FDB栄養成分単位変換 "
	xStr = xStr & " on	M_FDB栄養成分単位変換.企業CD							=	WM_FDB栄養成分単位変換.企業CD	"					
	xStr = xStr & " and	M_FDB栄養成分単位変換.企業食材CD						=	WM_FDB栄養成分単位変換.企業食材CD	"				
	xStr = xStr & " and	M_FDB栄養成分単位変換.業者CD							=	WM_FDB栄養成分単位変換.業者CD	"					
	xStr = xStr & " and	M_FDB栄養成分単位変換.業者食材CD						=	WM_FDB栄養成分単位変換.業者食材CD	"				
	xStr = xStr & " and	M_FDB栄養成分単位変換.メーカーコード					=	WM_FDB栄養成分単位変換.メーカーコード	"			
	xStr = xStr & " and	M_FDB栄養成分単位変換.メーカープライベートコード		=	WM_FDB栄養成分単位変換.メーカープライベートコード	"
	xStr = xStr & " and	M_FDB栄養成分単位変換.共通商品コード					=	WM_FDB栄養成分単位変換.共通商品コード	"	
	xStr = xStr & " Where WM_FDB栄養成分単位変換.SESSIONID						= '" & Session.SessionID & "'"
	xStr = xStr & " AND WM_FDB栄養成分単位変換.作成日時							= '" & apSakuseiTime & "'"
	'■変換倍率に変化があったもの■
	xStr = xStr & " AND (WM_FDB栄養成分単位変換.変換倍率							<> M_FDB栄養成分単位変換.変換倍率 "
	'■ワークデータがないもの■
	xStr = xStr & " or   WM_FDB栄養成分単位変換.変換倍率							is null )"
	objConn.execute xStr, aplngRecCnt
	if err=0 then
		'ﾛｸﾞ
		Call csInsLog(1,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csOutputLogTxt(Err.Number,"afKoushin(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "fmf150")
		Call csInsLog(1,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.RollbackTrans
		Call asErrorHTML_DATA(SQL_NG)
		Exit Function
	End If
	'■Insert■
	xStr = " INSERT INTO M_FDB栄養成分単位変換 "
	xStr = xStr & " (	企業CD "
	xStr = xStr & " ,	企業食材CD "
	xStr = xStr & " ,	業者CD "
	xStr = xStr & " ,	業者食材CD "
	xStr = xStr & " ,	メーカーコード "
	xStr = xStr & " ,	メーカープライベートコード "
	xStr = xStr & " ,	共通商品コード "
	xStr = xStr & " ,	計算単位 "
	xStr = xStr & " ,	変換倍率 "
	xStr = xStr & " ,	ユーザID "
	xStr = xStr & " ,	更新日付 "
	xStr = xStr & " ) "
	xStr = xStr & " SELECT "
	xStr = xStr & " 	WM_FDB栄養成分単位変換.企業CD "
	xStr = xStr & " ,	WM_FDB栄養成分単位変換.企業食材CD "
	xStr = xStr & " ,	WM_FDB栄養成分単位変換.業者CD "
	xStr = xStr & " ,	WM_FDB栄養成分単位変換.業者食材CD "
	xStr = xStr & " ,	WM_FDB栄養成分単位変換.メーカーコード "
	xStr = xStr & " ,	WM_FDB栄養成分単位変換.メーカープライベートコード "
	xStr = xStr & " ,	WM_FDB栄養成分単位変換.共通商品コード "
	xStr = xStr & " ,	WM_FDB栄養成分単位変換.計算単位 "
	xStr = xStr & " ,	WM_FDB栄養成分単位変換.変換倍率 "
	xStr = xStr & " ,	'" & Session("LogonID") & "' as ユーザID "
	xStr = xStr & " ,	'" & cfSetDatetime() & "' as 更新日付 "
	xStr = xStr & " FROM WM_FDB栄養成分単位変換"
	xStr = xStr & " left join M_FDB栄養成分単位変換 "
	xStr = xStr & " on	M_FDB栄養成分単位変換.企業CD							=	WM_FDB栄養成分単位変換.企業CD	"					
	xStr = xStr & " and	M_FDB栄養成分単位変換.企業食材CD						=	WM_FDB栄養成分単位変換.企業食材CD	"				
	xStr = xStr & " and	M_FDB栄養成分単位変換.業者CD							=	WM_FDB栄養成分単位変換.業者CD	"					
	xStr = xStr & " and	M_FDB栄養成分単位変換.業者食材CD						=	WM_FDB栄養成分単位変換.業者食材CD	"				
	xStr = xStr & " and	M_FDB栄養成分単位変換.メーカーコード					=	WM_FDB栄養成分単位変換.メーカーコード	"			
	xStr = xStr & " and	M_FDB栄養成分単位変換.メーカープライベートコード		=	WM_FDB栄養成分単位変換.メーカープライベートコード	"
	xStr = xStr & " and	M_FDB栄養成分単位変換.共通商品コード					=	WM_FDB栄養成分単位変換.共通商品コード	"	
	xStr = xStr & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xStr = xStr & " AND 作成日時 = '" & apSakuseiTime & "'"
	'■ワークにはあってマスタにはないもの■
	xStr = xStr & " AND WM_FDB栄養成分単位変換.変換倍率 is not null"
	xStr = xStr & " AND M_FDB栄養成分単位変換.変換倍率 is null  "
		
	objConn.execute xStr, aplngRecCnt
	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(1,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csOutputLogTxt(Err.Number,"afKoushin(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "fmf150")
		Call csInsLog(1,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.RollbackTrans
		Call asErrorHTML_DATA(SQL_NG)
		Exit Function
	End If
	
	objConn.CommitTrans

	afKoushin=true
	
End function
%>

<%
Sub asGetData()
'************************************************************************
'*  関数名　　: Sub asGetData() 
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xStr
Dim xCnt
Dim xMenuTbl
Dim xKeyKbn
Dim xKeyNm
Dim xKeyCd
Dim xNewNm

	on error resume next
	'☆★☆★☆fmf150のvbscriptよりWM_FDB栄養成分単位変換作成☆★☆★☆
	if afFDBdataSearch(Session("wk_ComCD"), Session("BrcCD"), apSakuseiTime) = false then
		Call csOutputLogTxt(Err.Number,"asGetData(meisai.asp):" & Err.Description & "WM_FDB栄養成分単位変換作成に失敗しました", "Error", "fmf150")
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	end if
	'☆★☆★☆fmf150のvbscriptよりWM_FDB栄養成分単位変換作成☆★☆★☆

	'初回なので0を渡す
	apintSerchHoukou = 0
		
	Call asEditMeisai
End sub
%>

<%
Sub asEditMeisai
'************************************************************************
'*  関数名　　: Sub asEditMeisai
'*  版数　　　: 001
'*  機能概要　: 明細に表示するデータの格納
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************

	xStr = " SELECT * FROM WM_FDB栄養成分単位変換 "
	xStr = xStr &	" WHERE SESSIONID = '" & Session.SessionID & "'"
	xStr = xStr &	" AND 作成日時 = '" & apSakuseiTime & "'"
	xStr = xStr &	" ORDER BY 企業食材CD, 業者食材CD"	
		
	'検索結果を配列に格納
	apResult = cfMkSearchTbl(xStr,apintSerchHoukou,Cint(apintKensu),apintRecNum,aplngTotalCnt,apstrMstData,false)

	select case apResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number,"asEditMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "fmf150")
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	case else
	'HTML文作成
		'明細作成
		call asEditHTML
	end select	
End Sub
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xIdx
Dim xButtonBack
Dim xButtonNext
Dim xClass
Const COL_KigyoShokuxaiCD=3
Const COL_KigyoShokuxaiNm=4
Const COL_TyouriTanni=12
Const COL_KeisanTanni=13
Const COL_HenkanBairitu=14
Const COL_GyoshaShokuzaiCD=6
Const COL_GyoshaShokuzaiNm=7
Const COL_SiiresakiNm=8
Const COL_Changeflg=15

'HTML作成	
%>
<body onload = "CommandRedrawOK();frmAction.hidOldKensu.value=frmAction.selPage.value;" onunload="ajWindowChk()">
	<form action="meisai.asp" method="post" name="frmAction" target="_self">
	<!--ボタン・件数部-->

	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" WIDTH="980px" height="80%">
		<tr height="22px">
		<td width="*">
			<a href="javascript:ajPop();"><font color="red">項目説明はここをクリック</font></a>
		</td>
		<td width="310px"align="right" class="tdChgData">前回登録時の計算単位が現在の計算単位と異なる食材</td>
		</tr>
	<tr><td>
<%
	'改ページボタン表示判別
	select case apResult
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='if(afCheckData() == true){frmAction.hidKensakuHoukou.value=1;frmAction.hidPhaseFlg.value=2;frmAction.submit();}'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='if(afCheckData() == true){frmAction.hidKensakuHoukou.value=2;frmAction.hidPhaseFlg.value=2;frmAction.submit();}'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='if(afCheckData() == true){frmAction.hidKensakuHoukou.value=2;frmAction.hidPhaseFlg.value=2;frmAction.submit();}'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='if(afCheckData() == true){frmAction.hidKensakuHoukou.value=1;frmAction.hidPhaseFlg.value=2;frmAction.submit();}'>"
	end select
%>
		<!-- ボタン表示(ボタン全使用可) -->
		<div id="Layer_Buttom" style="position:absolute; z-index:1;top:45px;overflow: hidden;">
		<table ALIGN="center" WIDTH="980px" BORDER="0" CELLSPACING="1" CELLPADDING="1">
<!--		<div id="Layer_Buttom" style="position:absolute; width:980px; height:80%; z-index:1; left:5px; top: 40px;overflow: auto;">-->
			<td width="30%" align="right"><%=xButtonBack%></td>
			<td NOWRAP align="center" width="40%">
			<table align="center" border="1" cellPadding="1" cellSpacing="1" width="100%" bordercolor="black">
			<tr><td NOWRAP height="21px" align="center" class="tdHead">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aplngTotalCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="if(afCheckData() == true){MovePage(this.value);}else{frmAction.selPage.value=frmAction.hidOldKensu.value;}">
				<%for xIdx=1 to (clng(aplngTotalCnt)+clng(apintKensu)-1)\clng(apintKensu)
					if xIdx = clng(apintRecNum)/clng(apintKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<input type="hidden" name="hidOldKensu">
				<font color="white"> / <% = (clng(aplngTotalCnt)+clng(apintKensu)-1)\clng(apintKensu) %>ページ）
				</font></td></tr>
			</table></div></td>
		<td align="left" width="30%"><%=xButtonNext%></td></tr>
	</table>
	<table ALIGN="center" WIDTH="980px" ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="black">
	<div id="Layer_Top" style="position:absolute;width:980px; height:60px; z-index:1; left:5px; top: 65px;overflow: hidden;">
	<tr height="22px">
		<td noWrap width="100px" ALIGN="center" class="tdHead"><font color="white">企業食材ｺｰﾄﾞ</font></td>
		<td noWrap width="220px" ALIGN="center" class="tdHead"><font color="white">企業食材名称</font></td>
		<td noWrap width="60px" ALIGN="center" class="tdHead"><font color="white">調理単位</font></td>
		<td noWrap width="60px" ALIGN="center" class="tdHead"><font color="white">計算単位</font></td>
		<td noWrap width="90px" ALIGN="center" class="tdHead"><font color="white">変換倍率</font></td>
		<td noWrap width="100px" ALIGN="center" class="tdHead"><font color="white">業者食材ｺｰﾄﾞ</font></td>
		<td noWrap width="220px" ALIGN="center" class="tdHead"><font color="white">業者食材名称</font></td>
		<td noWrap width="140px" ALIGN="center" class="tdHead"><font color="white">仕入先名</font></td></tr><!--</table></Div>
	<!--<table ALIGN="center" WIDTH="980px" ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">-->
	<%
	for xIdx = 0 to ubound(apstrMstData,2)
	%>
	<%
	if apstrMstData(COL_Changeflg,xIdx) = "1" then
		xClass="tdChgData"
	else
		xClass="tdData"
	end if
	%>
	<tr height="22px">
		<td  ALIGN="left"	width="100px" class="<%=xClass%>"><%=apstrMstData(COL_KigyoShokuxaiCD,xIdx)%></td>
		<Input type="hidden" name="hidKigyoShokuzaiCd" value="<%=apstrMstData(COL_KigyoShokuxaiCD,xIdx)%>">
		<td  ALIGN="left"	width="220px" class="<%=xClass%>"><%=apstrMstData(COL_KigyoShokuxaiNm,xIdx)%></td>
		<td  ALIGN="center" width="60px" class="<%=xClass%>"><%=apstrMstData(COL_TyouriTanni,xIdx)%></td>
		<td  ALIGN="center"	width="60px" class="<%=xClass%>">
		<%if ((apstrMstData(COL_KeisanTanni,xIdx)="") or isnull(apstrMstData(COL_KeisanTanni,xIdx))) then%>
		&nbsp;
		<%else%>
		<%=apstrMstData(COL_KeisanTanni,xIdx)%>
		<%end if%></td>
		<td  ALIGN="left" width="90px" class="<%=xClass%>">
		<input type="text" style="text-ALIGN:right" name="txtHenkanBairitu" value="<%=apstrMstData(COL_HenkanBairitu,xIdx)%>" size="14" maxlength="11" onKeyPress="return ajsubmitStop(event);">
		</td>
		<td  ALIGN="left"	width="100px" class="<%=xClass%>"><%=apstrMstData(COL_GyoshaShokuzaiCD,xIdx)%></td>
		<Input type="hidden" name="hidGyoshaShokuzaiCd" value="<%=apstrMstData(COL_GyoshaShokuzaiCD,xIdx)%>">
		<td  ALIGN="left" width="220px" class="<%=xClass%>"><%=apstrMstData(COL_GyoshaShokuzaiNm,xIdx)%></td>
		<td  ALIGN="left" width="140px" class="<%=xClass%>"><%=apstrMstData(COL_SiiresakiNm,xIdx)%></td></tr>
	<%	
	next
	%>
	</div>
	</table>
	<br><br>
		<input type="hidden" name="selHyoujiKensuList" value="<%=apintKensu%>">
		<input type="hidden" name="hidSakuseiTime" value="<%=apSakuseiTime%>">
		<input type="hidden" name="hidKensakuHoukou" value="<%=apintSerchHoukou%>">
		<input type="hidden" name="hidRcdNumber" value="<%=apintRecNum%>">
		<input type="hidden" name="hidPhaseFlg">
	</form>
	</td>
	</tr>
	</table>
	</body>
	</html>
<%call cfChgStrToNum%>
<%call cfFormatNumber%>
<script Language="JavaScript">
<!--
//textが一つの時SubmitStop
function ajsubmitStop(jevent){
	if (!jevent) var jevent = window.event;

	if(jevent.keyCode == 13)
		return false;
}
//項目説明ﾎﾟｯﾌﾟｳｲﾝﾄﾞｳを開く
var popHelp;
function ajPop()
{
var url
var option
	ajWindowChk();
	url = 'pop.asp'
	option = 'width=450,height=100,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'
	popHelp = window.open(url,'Help',option)
}
//項目説明ﾎﾟｯﾌﾟｳｲﾝﾄﾞｳを閉じる
function ajWindowChk()
{
	if (popHelp==null){
		return true;	}
	if (popHelp.closed){
		return true;
	}else{
		popHelp.close();}
}
function MovePage(xNum)
{
	frmAction.hidKensakuHoukou.value=1;
	frmAction.hidPhaseFlg.value=2;
	frmAction.hidRcdNumber.value=<% = apintKensu%> * (xNum - 2);
	frmAction.submit();
}

<%
	Call csFuncIsBlank
	Call csFuncIsNumeric
	Call csFuncIsNumeric2 %>
	
// 更新データチェック
function afCheckData() {
<%Dim apIdx %>
<%If UBound(apstrMstData, 2) = 0 Then %>
	if(frmAction.txtHenkanBairitu.value != '') {//変換倍率が入力されてたら
			// 変換倍率チェック(数値6桁,小数点以下3桁)
			cfToHankaku(frmAction.txtHenkanBairitu)
			if(csFuncIsNumeric(frmAction.txtHenkanBairitu) == false){return false;}
			if(csFuncIsNumeric2(frmAction.txtHenkanBairitu, 6, 4) == false){return false;}
			// 変換倍率・マイナスチェック
			if(frmAction.txtHenkanBairitu.value < 0){
				alert("変換倍率にマイナス値は設定できません");
				frmAction.txtHenkanBairitu.focus();
				return false;
			}
			// 変換倍率・0チェック
			if(frmAction.txtHenkanBairitu.value == 0){
				alert("変換倍率に0は設定できません");
				frmAction.txtHenkanBairitu.focus();
				return false;
			}
		}
	return true;
<% Else %>
	<%For apIdx = 0 To UBound(apstrMstData, 2) %>
		if(frmAction.txtHenkanBairitu[<%=apIdx%>].value != '') {//変換倍率が入力されてたら
				// 変換倍率・数値チェック(数値6桁,小数点以下3桁)
				cfToHankaku(frmAction.txtHenkanBairitu[<%=apIdx%>])
				if(csFuncIsNumeric(frmAction.txtHenkanBairitu[<%=apIdx%>]) == false){return false;}
				if(csFuncIsNumeric2(frmAction.txtHenkanBairitu[<%=apIdx%>], 6, 4) == false){return false;}
				// 変換倍率・マイナスチェック
				if(frmAction.txtHenkanBairitu[<%=apIdx%>].value < 0){
					alert("変換倍率にマイナス値は設定できません");
					frmAction.txtHenkanBairitu[<%=apIdx%>].focus();
					return false;
				}
				// 変換倍率・0チェック
				if(frmAction.txtHenkanBairitu[<%=apIdx%>].value == 0){
					alert("変換倍率に0は設定できません");
					frmAction.txtHenkanBairitu[<%=apIdx%>].focus();
					return false;
				}
			}
	<%Next %>
	return true;
<%End If %>
return true;
}

//■全角数字を半角数字に直す■
function cfToHankaku(apData)
{
	var xValue = apData.value;
	var ZenByte = "あ".length;
	var zenkaku = "０１２３４５６７８９";
	var hankaku = "0123456789";
	
	for(cnt=0;cnt<=hankaku.length-1;cnt++){
	  chktarget = zenkaku.substring(cnt*ZenByte,cnt*ZenByte+ZenByte);
	  while(xValue.indexOf(chktarget) >= 0){
	    xValue = xValue.substring(0,xValue.indexOf(chktarget))
	             + hankaku.charAt(cnt)
	             + xValue.substring(xValue.indexOf(chktarget)
	             + ZenByte,xValue.length);
	  }
	}
	apData.value=xValue;
	return true;
}

//-->
</script>
<%
end sub
%>

<%
Sub asEditEndHTML
'************************************************************************
'*  関数名　　: Sub asEditEndHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************
%>
	<body onload = "CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
		<font color="red"><strong>更新が終了しました</strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>

<%
Sub asErrorHTML_DATA(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: pErr:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xMsg

	select case pErr
	case SQL_NG
		xMsg="データベースエラー(管理者に問い合わせてください)"
	case SQL_DATA_NONE
		xMsg="検索データはありませんでした"
	case else
		xMsg="処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
%>
	<body onload = "CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
		<font color="red"><strong><%=xMsg%></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>
