<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: レシピマスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/20 Ver 001 版数を001とする  by 林田
'*　　　　　　　　: 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*　　　　　　　　: 2001/05/01 Ver 003 入力ﾘｾｯﾄの位置変更　by 田中
'*  　　　　　　　: 2005/01/18 Ver 004 DL/UL機能の追加  by 元野
'*  　　　　　　　: 2006/07/19 Rev 6.7.19 店舗ﾚｼﾋﾟ、基本食材対応  by 山村
'*                : 2010/01/22 Rev 9.11.30 検索条件(対象期間)追加 by 池松
'*          　　  : 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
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
//表示件数セット
function asSetCookie(){
	csSetCookie("DefaultKensu",frmSearch.selHyoujiKensuList.value);
}

//-->
</script>
</head>
<%
	Call csGetCookie
	Call csSetCookie
	Call csChgSecondListValue
	call csChgThirdListValue
	
Dim apstrGyotaiM()			'業態
Dim apintGyotaiCnt
Dim apstrTenpoM()			'店舗
Dim apinTenpoCnt
Dim apstrMenuGrpM()			'ﾒﾆｭｰｸﾞﾙｰﾌﾟ
Dim apintMenuGrpCnt
Dim apResultMenuGrp
Dim apstrTMenuGrpM()		'ﾒﾆｭｰｸﾞﾙｰﾌﾟ
Dim apintTMenuGrpCnt
Dim apResultTMenuGrp
Dim apstrMenuBumonM()		'ﾒﾆｭｰ部門
Dim apintMenuBumonCnt
Dim apResultMenuBumon
Dim apstrTMenuBumonM()		'店舗ﾒﾆｭｰ部門
Dim apintTMenuBumonCnt
Dim apResultTMenuBumon
Dim apstrMenuBunruiM1()		'ﾒﾆｭｰ分類1
Dim apintMenuBunrui1Cnt
Dim apstrMenuBunruiM2()		'ﾒﾆｭｰ分類2
Dim apintMenuBunrui2Cnt

Dim aglngTotalData			'検索データ総数
Dim agblnResultFlg			'検索結果フラグ
Dim aplngKigyoCd			'引継企業コード

	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aplngKigyoCd = Session("wk_ComCD")

	'業態マスタを検索し、データを配列に格納
	if afGetMaster = False then exit sub
	call asEditJavascript
	call asEditHTML
	
	'DB接続解除
	call cfCloseDatabase
end sub


Sub asEditHTML	

'---- add-sta (Rev 9.11.30) by y.ikematsu ----
	Dim xstrNowDate	'現在日時
	Dim xIdx
	
	'現在日時取得
	xstrNowDate  = cfSetDatetime
'---- add-end (Rev 9.11.30) by y.ikematsu ----

%>
<body onload="frmSearch.selHyoujiKensuList.focus();asSetKensu();ajEditInnerHTML();">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table WIDTH="655px" HEIGHT="20px" BORDER="1"  CELLSPACING="1" CELLPADDING="0"
						bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
						bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" 
						bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
	<!--表示件数-->
	<tr height="23px">
		<td NOWRAP WIDTH="80px" bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">表示件数</font></td>
		<td NOWRAP WIDTH="160px" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<select size="1" id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<option value=5>5</option>
				<option value=10 selected>10</option>
				<option value=15>15</option>
				<option value=20>20</option>
				<option value=25>25</option>
			</select>件</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" WIDTH="80px"><font color="white">表示商品区分</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" WIDTH="120px">
			<input type="radio" name="radMenuKbn" value="0" checked onclick="ajVisible();">ﾒﾆｭｰ
			<input type="radio" name="radMenuKbn" value="1" onclick="ajVisible();">半製品</td>
		<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" align="center">
			<input type="button" value="入力リセット" style="HEIGHT: 22px; WIDTH: 80px" id="reset1" name="resClear"	
			       onclick="reset();asSetKensu();ajVisible();ajEditInnerHTML();">
		</td>
	</tr>
<%	if Session("Wk_ComType")="3" then	%> 
	<tr height="23px" id="idRowDisp">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">表示ﾒﾆｭｰ</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" >
			<input type="radio" name="radDispMenu" value="0" onclick="ajEditInnerHTML();" checked>業態ﾒﾆｭｰ
			<input type="radio" name="radDispMenu" value="1" onclick="ajEditInnerHTML();">店舗ﾒﾆｭｰ</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">新旧区分</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			<input type="radio" name="radOldNewKbn" value="0" checked>共通
			<input type="radio" name="radOldNewKbn" value="1" >旧ﾒﾆｭｰ
			<input type="radio" name="radOldNewKbn" value="2" >新ﾒﾆｭｰ</td>
	<tr height="23px">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" >
		<font color="white" id="idKeyName">業態名</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" id="idKeyField"></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">ﾚｼﾋﾟ設定単位</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2" >
			<input type="radio" name="radRecipeKbn" value="0" onclick="ajEditInnerHTML();" disabled>企業
			<input type="radio" name="radRecipeKbn" value="1" onclick="ajEditInnerHTML();" checked >業態
			<input type="radio" name="radRecipeKbn" value="2" onclick="ajEditInnerHTML();">業態/店舗
			<input type="radio" name="radRecipeKbn" value="3" onclick="ajEditInnerHTML();">店舗</td>
<%	else	%>
	<tr height="23px">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" >
		<font color="white" id="idKeyName">店舗名</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" id="idKeyField">
			<select size="1" id="selTenpoList" name="selTenpoList" style="WIDTH:100%">
<%				call csMakeList(apstrTenpoM,0,1,null,false,apinTenpoCnt)%>
			</select>
			<input type="hidden" name="radDispMenu" value="0" >
			<input type="hidden" name="radRecipeKbn" value="3">
		</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">新旧区分</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			<input type="radio" name="radOldNewKbn" value="0" checked>共通
			<input type="radio" name="radOldNewKbn" value="1" >旧ﾒﾆｭｰ
			<input type="radio" name="radOldNewKbn" value="2" >新ﾒﾆｭｰ</td>
<%	end if	%>
	</tr>
	<tr height="23px" id="idRowMenu">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>">
			<select size="1" id="selMenuGrpList" name="selMenuGrpList" style="WIDTH:100%" onchange="ajChageGrp();">
			</select>
		</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">ﾒﾆｭｰ部門名</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			<select size="1" id="selMenuBumonList" name="selMenuBumonList" style="WIDTH:100%">
			</select>
		</td>
	</tr>
	<tr height="23px" id="idRowMenuBunrui">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">ﾒﾆｭｰ分類1</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>">
			<select size="1" id="idMenuBunrui1" name="selMenuBunrui1" style="WIDTH:100%">
<%				call csMakeList(apstrMenuBunruiM1,0,1,null,true,apintMenuBunrui1Cnt)%>
			</select>
		</td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">ﾒﾆｭｰ分類2</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			<select size="1" id="idMenuBunrui2" name="selMenuBunrui2" style="WIDTH:100%">
<%				call csMakeList(apstrMenuBunruiM2,0,1,null,true,apintMenuBunrui2Cnt)%>
			</select>
		</td>
	</tr>

	<tr height="23px">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" ><font color="white">コード</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" >
			<INPUT TYPE="TEXT" NAME="txtFrom" style="width:114px; text-align:right" maxlength="14"> ～
			<INPUT TYPE="TEXT" NAME="txtTo" style="width:114px; text-align:right" maxlength="14"></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" >
			<font color="white">名称</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
			＊<INPUT TYPE="TEXT" NAME="txtName" style="width:193px; text-align:left" maxlength="25">＊</td>
		<input type="hidden" name="hidKbn" value="">
	</tr>
	
<% '---- add-sta (Rev 9.11.30) by y.ikematsu ---- %>
	<tr height="23px" id="idRowMenuDate">
		<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE%>" >
			<font color="white">対象日</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="4">
			<SELECT size='1' name='selDateY' style='HEIGHT:20px; WIDTH:55px'>
			<%For xIdx = datepart("yyyy",xstrNowDate)-2 To datepart("yyyy",xstrNowDate)+2%>
				<OPTION value='<%=xIdx%>' <%If (xIdx = datepart("yyyy",xstrNowDate)) Then Response.Write(" selected") End If%>><%=xIdx%></OPTION>
			<%Next%>
			</SELECT>年
			<!-- <input type="text" name="selDateY" style='HEIGHT:20px; WIDTH:40px;' maxlength="4">年 -->
			<SELECT size='1' name='selDateM' style='HEIGHT:20px; WIDTH:40px'>
			<%For xIdx = 1 To 12%>
				<OPTION value='<%=xIdx%>' <%If (xIdx = datepart("m",xstrNowDate)) Then Response.Write(" selected") End If%>><%=xIdx%></OPTION>
			<%Next%>
			</SELECT>月 	
			<SELECT size='1' name='selDateD' style='HEIGHT:20px; WIDTH:40px'>
			<%For xIdx = 1 To 31 %>
				<OPTION value='<%=xIdx%>' <%If (xIdx = datepart("d",xstrNowDate)) Then Response.Write(" selected") End If%>><%=xIdx%></OPTION>
			<%Next %>
			</SELECT>日
		</td>
	</tr>
<% '---- add-end (Rev 9.11.30) by y.ikematsu ---- %>
	
	</table>
	</form>
</body>
</html>
<%
end sub
%>

<%
Function afGetMaster()
'************************************************************************
'*  関数名　　: afGetMaster() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部のマスタデータセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/10 Ver 001 版数を001とする  by yamamura
'************************************************************************
Dim xSql

	afGetMaster=false

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(98)
		exit function
	end if
	
	xSql = " SELECT 業態CD,業態名称 FROM M_業態"
	xSql = xSql & " WHERE 企業CD= " & aplngKigyoCd 
	xSql = xSql & " ORDER BY 業態CD"

	'検索データの取得
	select case cfMkArraySearchData(xSql,apintGyotaiCnt,apstrGyotaiM,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit Function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit Function
	end select
	
	xSql = " SELECT 店舗CD,店舗名称 FROM M_店舗"
	xSql = xSql & " WHERE 企業CD= " & aplngKigyoCd 
	xSql = xSql & "   AND 店舗区分<>1" 
	if Session("Wk_ComType")="4" then
		xSql = xSql & "   AND 店舗CD=" & Session("WK_BrcCd") 
	end if
	xSql = xSql & " ORDER BY 店舗CD"

	'検索データの取得
	select case cfMkArraySearchData(xSql,apinTenpoCnt,apstrTenpoM,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit Function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit Function
	end select
	
	'業態単位でのﾒﾆｭｰｸﾞﾙｰﾌﾟ
	xSql = " SELECT 業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ"
	xSql = xSql & " WHERE 企業CD= " & aplngKigyoCd 
	xSql = xSql & " ORDER BY 業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"

	'検索データの取得
	apResultMenuGrp=cfMkArraySearchData(xSql,apintMenuGrpCnt,apstrMenuGrpM,false)
	select case apResultMenuGrp
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit Function
	case else
		cgstrSecondValueNm	= "valGrpCd"	'メニューグループリストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtGrpNm"		'メニューグループリストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntGrp"		'メニューグループリスト親毎カウント JAVA格納配列名
			
		'GLOBAL変数にセットする
		Call csMoveArray(apstrGyotaiM,cgintFirst)
		Call csMoveArray(apstrMenuGrpM,cgintSecond)
		Call csMakeSecondArray(apResultMenuGrp,apintGyotaiCnt,0,0,1,2)

	end select

	'業態単位でのﾒﾆｭｰ部門
	xSql = " SELECT 業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称 FROM M_ﾒﾆｭｰ部門"
	xSql = xSql & " WHERE 企業CD= " & aplngKigyoCd 
	xSql = xSql & " ORDER BY 業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD"

	'検索データの取得
	apResultMenuBumon=cfMkArraySearchData(xSql,apintMenuBumonCnt,apstrMenuBumonM,false)
	select case apResultMenuBumon
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit Function
	case else
		cgstrThirdValueNm	= "valBumonCd"	'メニュー部門リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm = "txtBumonNm"		'メニュー部門リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm	= "cntBumon"	'メニュー部門リスト親毎カウント JAVA格納配列名
			
		'GLOBAL変数にセットする
		call csMoveArray(apstrMenuBumonM,cgintThird)
		call csMakeThirdArray(apResultMenuBumon,apintGyotaiCnt,0,0,1,0,1,2,3)

	end select


	'店舗単位でのﾒﾆｭｰｸﾞﾙｰﾌﾟ
	xSql = " SELECT 店舗CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 FROM"
	xSql = xSql & " (SELECT 企業CD,業態CD,店舗CD,店舗名称 FROM M_店舗"
	xSql = xSql & " WHERE 企業CD= " & aplngKigyoCd 
	xSql = xSql & "   AND 店舗区分<>1) WK_店舗" 
	xSql = xSql & " INNER JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ"
	xSql = xSql & "   ON WK_店舗.企業CD=M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD"
	xSql = xSql & "  AND WK_店舗.業態CD=M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD"
	xSql = xSql & " ORDER BY WK_店舗.店舗CD,M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"

	'検索データの取得
	apResultTMenuGrp=cfMkArraySearchData(xSql,apintTMenuGrpCnt,apstrTMenuGrpM,false)
	select case apResultMenuGrp
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit Function
	case else
		cgstrSecondValueNm	= "valTGrpCd"	'メニューグループリストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTGrpNm"		'メニューグループリストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTGrp"		'メニューグループリスト親毎カウント JAVA格納配列名
			
		'GLOBAL変数にセットする
		Call csMoveArray(apstrTenpoM,cgintFirst)
		Call csMoveArray(apstrTMenuGrpM,cgintSecond)
		Call csMakeSecondArray(apResultTMenuGrp,apinTenpoCnt,0,0,1,2)
	end select

	'店舗単位でのﾒﾆｭｰ部門
	xSql = " SELECT 店舗CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称 FROM M_店舗ﾒﾆｭｰ部門"
	xSql = xSql & " WHERE 企業CD= " & aplngKigyoCd 
	xSql = xSql & " ORDER BY 店舗CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD"

	'検索データの取得
	apResultTMenuBumon=cfMkArraySearchData(xSql,apintTMenuBumonCnt,apstrTMenuBumonM,false)
	select case apResultTMenuBumon
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit Function
	case else
		cgstrThirdValueNm	= "valTBumonCd"		'メニュー部門リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm = "txtTBumonNm"		'メニュー部門リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm	= "cntTBumon"		'メニュー部門リスト親毎カウント JAVA格納配列名
			
		'GLOBAL変数にセットする
		call csMoveArray(apstrTMenuBumonM,cgintThird)
		call csMakeThirdArray(apResultTMenuBumon,apinTenpoCnt,0,0,1,0,1,2,3)

	end select


	'ﾒﾆｭｰ分類
	xSql = " SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類"
	xSql = xSql & " WHERE 企業CD= " & aplngKigyoCd 
	xSql = xSql & "   AND ﾒﾆｭｰ分類区分=1" 
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD"

	'検索データの取得
	select case cfMkArraySearchData(xSql,apintMenuBunrui1Cnt,apstrMenuBunruiM1,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit Function
	end select
	'ﾒﾆｭｰ分類
	xSql = " SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類"
	xSql = xSql & " WHERE 企業CD= " & aplngKigyoCd 
	xSql = xSql & "   AND ﾒﾆｭｰ分類区分=2" 
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD"

	'検索データの取得
	select case cfMkArraySearchData(xSql,apintMenuBunrui2Cnt,apstrMenuBunruiM2,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit Function
	end select

	afGetMaster = True

end Function
%>

<%	
Sub asEditJavascript
'************************************************************************
'*  関数名　　: asEditJavascript() 
'*  版数　　　: 001
'*  機能概要　: InnerHTML用Javascript作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/10 Ver 001 版数を001とする  by yamamura
'************************************************************************
Dim xIdx
%>
<script Language="JavaScript">
<!--
function ajChangeKey(pjKbn){
	if (pjKbn==1){
		idKeyName.innerText="業態名"}
	else{
		idKeyName.innerText="店舗名"}
}

function ajEditInnerHTML(){
var jHTML;
var jKbn
<%	if Session("Wk_ComType")="3" then	%> 

	if (frmSearch.radMenuKbn[0].checked==true){
		if (frmSearch.radDispMenu[0].checked==false){
			frmSearch.radRecipeKbn[1].disabled=true;
			frmSearch.radRecipeKbn[3].disabled=false;
			if (frmSearch.radRecipeKbn[1].checked==true){
				frmSearch.radRecipeKbn[3].checked=true;}
			jKbn=0;
		}else{
			frmSearch.radRecipeKbn[3].disabled=true;
			frmSearch.radRecipeKbn[1].disabled=false;
			if (frmSearch.radRecipeKbn[3].checked==true){
				frmSearch.radRecipeKbn[1].checked=true;}
			jKbn=1;
		}
	}else{
		if (frmSearch.radRecipeKbn[3].checked==true){
			jKbn=0;}
		else{
			jKbn=1;}
	}
	
	if (jKbn==1){
		jHTML =	"<select size=1 id=selGyotaiList name=selGyotaiList style='WIDTH:100%'";
		jHTML = jHTML +	"onchange='csChgSecondListValue(frmSearch.selMenuGrpList,this.selectedIndex,null,false,true,valGrpCd,txtGrpNm,cntGrp);ajOnchange(1);'>";
<%
		Response.write "	jHTML = jHTML +	" & Chr(34)
		for xIdx=0 to apintGyotaiCnt-1
			Response.write "<OPTION VALUE=" & apstrGyotaiM(0,xIdx) & ">" & apstrGyotaiM(1,xIdx) & "</OPTION>"
		next
		Response.write Chr(34) & ";"
%>	
	}else{
		jHTML =	"<select size=1 id=selTenpoList name=selTenpoList style='WIDTH:100%'";
		jHTML = jHTML +	"onchange='csChgSecondListValue(frmSearch.selMenuGrpList,this.selectedIndex,null,false,true,valTGrpCd,txtTGrpNm,cntTGrp)';ajOnchange(2);'>";
<%
		Response.write "	jHTML = jHTML +	" & Chr(34)
		for xIdx=0 to apinTenpoCnt-1
			Response.write "<OPTION VALUE=" & apstrTenpoM(0,xIdx) & ">" & apstrTenpoM(1,xIdx) & "</OPTION>"
		next
		Response.write Chr(34) & ";"
%>	
	}
	jHTML = jHTML +	"</select>";
	idKeyField.innerHTML = jHTML
<%	else	%>
	jKbn=0;
<%	end if	%>
	if (jKbn==1){
		csChgSecondListValue(frmSearch.selMenuGrpList,frmSearch.selGyotaiList.selectedIndex,null,false,true,valGrpCd,txtGrpNm,cntGrp);
	}else{
		csChgSecondListValue(frmSearch.selMenuGrpList,frmSearch.selTenpoList.selectedIndex,null,false,true,valTGrpCd,txtTGrpNm,cntTGrp);
	}
	ajOnchange(jKbn);
	ajChangeKey(jKbn);
	if (jKbn==1){
		if (frmSearch.radRecipeKbn[0].checked==true){
			frmSearch.selGyotaiList.disabled=true;}
		else{
			frmSearch.selGyotaiList.disabled=false;}
	}
	frmSearch.hidKbn.value=jKbn;
		
}

function ajOnchange(pjKbn){
	if (pjKbn==1){
		csChgThirdListValue(frmSearch.selMenuBumonList,frmSearch.selGyotaiList.selectedIndex,frmSearch.selMenuGrpList.selectedIndex,null,false,true,true,valBumonCd,txtBumonNm,cntBumon);
	}else{
		csChgThirdListValue(frmSearch.selMenuBumonList,frmSearch.selTenpoList.selectedIndex,frmSearch.selMenuGrpList.selectedIndex,null,false,true,true,valTBumonCd,txtTBumonNm,cntTBumon);
	}	
}
function ajVisible(){
	if (frmSearch.radMenuKbn[1].checked==false){
		idRowMenu.style.display="block";
		idRowMenu.style.visibility="visible";
		idRowMenuBunrui.style.display="block";
		idRowMenuBunrui.style.visibility="visible";
// ---- add-sta (Rev 9.11.30) by y.ikematsu ----
		idRowMenuDate.style.display="block";
		idRowMenuDate.style.visibility="visible";
// ---- add-end (Rev 9.11.30) by y.ikematsu ----
		
<%	if Session("Wk_ComType")="3" then	%> 
		idRowDisp.style.display="block";
		idRowDisp.style.visibility="visible";
		frmSearch.radRecipeKbn[0].disabled=true;
		frmSearch.radRecipeKbn[2].disabled=false;
		if (frmSearch.radRecipeKbn[0].checked==true){
			if (frmSearch.radDispMenu[1].checked==false){
				frmSearch.radRecipeKbn[1].checked=true;}
			else{
				frmSearch.radRecipeKbn[3].checked=true;}
		}
<%	else	%>
		frmSearch.radOldNewKbn[0].disabled=false;
		frmSearch.radOldNewKbn[1].disabled=false;
		frmSearch.radOldNewKbn[2].disabled=false;
<%	end if	%>
	}
	else{
		idRowMenu.style.display="none";
		idRowMenu.style.visibility="hidden";
		idRowMenuBunrui.style.display="none";
		idRowMenuBunrui.style.visibility="hidden";
// ---- add-sta (Rev 9.11.30) by y.ikematsu ----
		idRowMenuDate.style.display="none";
		idRowMenuDate.style.visibility="hidden";
// ---- add-end (Rev 9.11.30) by y.ikematsu ----
<%	if Session("Wk_ComType")="3" then	%> 
		idRowDisp.style.display="none";
		idRowDisp.style.visibility="hidden";
		frmSearch.radRecipeKbn[0].disabled=false;
		frmSearch.radRecipeKbn[2].disabled=true;
		if (frmSearch.radRecipeKbn[2].checked==true){
			frmSearch.radRecipeKbn[0].checked=true;}
			frmSearch.radRecipeKbn[1].disabled=false;
			frmSearch.radRecipeKbn[3].disabled=false;
<%	else	%>
		frmSearch.radOldNewKbn[0].disabled=true;
		frmSearch.radOldNewKbn[1].disabled=true;
		frmSearch.radOldNewKbn[2].disabled=true;
<%	end if	%>
	}
	ajEditInnerHTML();
	
}

function ajChageGrp(){
var jKbn
	jKbn=frmSearch.hidKbn.value
	ajOnchange(jKbn);
}
//-->
</script>

<%
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/20 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2006/07/10 Ver 002 全面見直し  by 山村
'************************************************************************
	'HTML作成%>
	
<script language="JavaScript">
<!--
function ajsubmit()
{
	parent.location.href="data_none.asp?pErr=<%=pErr%>" 
}
//-->
</script>
<body onload="ajsubmit();">
</body>
</html>
<%	
end sub
%>

