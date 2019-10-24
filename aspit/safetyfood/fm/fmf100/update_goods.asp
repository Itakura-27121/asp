<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: リストを表示
'*  備考　　　　　: FDB専用画面
'*  更新履歴　　  : 2009/11/4 Rev 9.11.4  新規作成  by Seike
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<%'↓文字化け対策のためheadタグ以下でinclude%>
<!--#INCLUDE FILE="vbscriptConst.asp" -->
<!--#INCLUDE FILE="javascript.asp" -->
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward(); 
//■全解除■
function ajChangePhaseAllKaijo()
{
	//■定義されているときだけ実行■
	if (parent.fraselect_item.frmSelectGoodsNew == undefined){
		return false;
	}
	//■データ変更フラグ立て■
	ajSetDataChangeflg();
	document.frmUpdateReloadGoods.hidPhase.value=1;
	parent.fraselect_item.frmSelectGoodsNew.hidPhase.value=2;
	return true;
}

//■全選択押下時前ボタンを押下不可にする■
function ajAllDisabled()
{
var xTxt
var xloop
var xloopNumber
	xTxt = document.frmUpdateReloadGoods.SakujoButton
	//■解除ボタンがひとつでも定義されているときだけ■
	if (xTxt != undefined){
		if (xTxt.length != undefined){
			xloopNumber = xTxt.length
			for(xloop = 0; xloop < xloopNumber; xloop++){
				xTxt[xloop].disabled = true;
			}
		}else{
			xTxt.disabled=true
		}
	}
	//■全解除ボタンは必ず2つ■
	document.frmUpdateReloadGoods.ZenKaijoButton[0].disabled = true;
	document.frmUpdateReloadGoods.ZenKaijoButton[1].disabled = true;
	//■登録ボタンは必ず2つ■
	document.frmUpdateReloadGoods.TourokuButton[0].disabled = true;
	document.frmUpdateReloadGoods.TourokuButton[1].disabled = true;
	
	if (parent.fraselect_item.alldata != undefined){
		parent.fraselect_item.ajAllDisabled();
	}
	return true;
}

//■全選択押下時前ボタンを押下可にする■
function ajAllabled()
{
var xTxt
var xloop
var xloopNumber
	xTxt = document.frmUpdateReloadGoods.SakujoButton
	//■解除ボタンがひとつでも定義されているときだけ■
	if (xTxt != undefined){
		if (xTxt.length != undefined){
			xloopNumber = xTxt.length
			for(xloop = 0; xloop < xloopNumber; xloop++){
				xTxt[xloop].disabled = false;
			}
		}else{
			xTxt.disabled=false;
		}
	}
	//■全解除ボタンは必ず2つ■
	document.frmUpdateReloadGoods.ZenKaijoButton[0].disabled = false;
	document.frmUpdateReloadGoods.ZenKaijoButton[1].disabled = false;
	//■登録ボタンは必ず2つ■
	document.frmUpdateReloadGoods.TourokuButton[0].disabled = false;
	document.frmUpdateReloadGoods.TourokuButton[1].disabled = false;
	return true;
}
//-->
</script>
<%
	Dim agstrItemInfo()		'商品情報テーブル
	Dim agstrItemNumber		'商品情報アイテム数
	Dim agstrITFInfo()		'ITF情報テーブル
	Dim agstrITFNumber		'ITF情報アイテム数
	Dim agstrNaiyakuInfo()	'内訳情報テーブル
	Dim agstrImgfileInfo()	'画像添付ファイル情報テーブル
	Dim xIdx				'Index用変数
	Dim xSql				'SQL文
	Dim xSelectItemCnt		'アイテム数
	Dim xSelectItemTbl()	'アイテムテーブル
	Dim apstrResult			'結果格納用変数
	Dim xbgcolor			'バックグラウンドカラー
	Dim xfontcolor			'フォントカラー
	Dim xShoriTbl			'処理テーブル
	Dim aplngKigyoCD		'企業CD
	
	Dim agintAlldeleteflg	'全消去実行フラグ
	
	call Main()
	
sub Main()

'セッションチェック
	if not cfSessionChk then exit sub

	if cfConnectDatabase = false then	'DB接続
		Call csOutputLogTxt(err.number, "Main(update_goods.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf100")
		call asDisplayMsg(99)
		exit Sub
	end if
	if Request("hidPhase") = "1" then
		call asAllKaijo
	elseif Request("hidPhase") = "2" then
	else
		call afMakeWMSentakuShohin(Request("hidDelphaseflg"),Request("hidKigyoTourokuflg"),Request("hidItemName"),Request("hidKigyoGyoushaCd"),Request("hidMakerCd"),Request("hidMakerprvCd"),Request("hidCommonCd"))
	end if
	'処理するテーブルを選択
	xShoriTbl = " WM_FDB商品情報条件設定_商品設定 "
	
	aplngKigyoCD = clng(Session("wk_ComCD"))
	
	'項目設定をSelect
	'◇◆◇◆　SELECT句　◆◇◆◇
	xSql =			" Select	distinct "
	'□■商品名 企業 > 関連付け商品 > 公開商品 の優先順位■□
	xSql = xSql	&	" case when M_FDB商品情報_商品基本他_企業.企業CD is null "
	xSql = xSql	&	"	   then case when M_FDB商品情報_商品基本他.業者CD is null "
	xSql = xSql	&	"				 then M_FDB商品情報_商品基本他_公開.商品名・長 "
	xSql = xSql	&	"				 else M_FDB商品情報_商品基本他.商品名・長 end "
	xSql = xSql	&	"	   else M_FDB商品情報_商品基本他_企業.商品名・長 end as 商品名・長 "
	xSql = xSql	&	" , WM_FDB商品情報条件設定_商品設定.業者CD "
	xSql = xSql &	" , WM_FDB商品情報条件設定_商品設定.メーカーコード "
	xSql = xSql &	" , WM_FDB商品情報条件設定_商品設定.メーカープライベートコード " 
	xSql = xSql &	" , WM_FDB商品情報条件設定_商品設定.共通商品コード " 
	xSql = xSql &	" , WM_FDB商品情報条件設定_商品設定.企業登録フラグ "
	'◇◆◇◆　FROM句　◆◇◆◇
	xSql = xSql	&	" from	WM_FDB商品情報条件設定_商品設定 "
	'▼M_FDB商品情報関連をM_FDB商品関連として Join▼
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT CASE WHEN M_FDB商品関連.企業CD <> 0 "
	xSql = xSql & "                    THEN M_FDB商品関連.企業CD "
	xSql = xSql & "                    ELSE " & aplngKigyoCD & " END AS 企業CD "
	xSql = xSql & "             , M_FDB商品関連.業者CD "
	xSql = xSql & "             , CASE WHEN M_FDB商品関連.FDBFLG = 0 "
	xSql = xSql & "                    THEN M_FDB商品関連.業者CD "
	xSql = xSql & "                    ELSE 0 END AS 変換業者CD "
	xSql = xSql & "             , M_FDB商品関連.業者食材CD "
	xSql = xSql & "             , M_FDB商品関連.メーカーコード "
	xSql = xSql & "             , M_FDB商品関連.メーカープライベートコード "
	xSql = xSql & "             , M_FDB商品関連.共通商品コード "
	xSql = xSql & "          FROM (SELECT MAX(M_FDB商品関連.企業CD) AS 企業CD "
	xSql = xSql & "                     , M_FDB商品関連.業者CD "
	xSql = xSql & "                     , M_FDB商品関連.業者食材CD "
	xSql = xSql & "                  FROM M_FDB商品関連 WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_FDB商品関連.企業CD = 0 "
	xSql = xSql & "                    OR M_FDB商品関連.企業CD = " & aplngKigyoCD
	xSql = xSql & "                 GROUP BY "
	xSql = xSql & "                       M_FDB商品関連.業者CD "
	xSql = xSql & "                     , M_FDB商品関連.業者食材CD "
	xSql = xSql & "               ) TBL_FDB商品関連 "
	xSql = xSql & "          LEFT JOIN "
	xSql = xSql & "               M_FDB商品関連  WITH(NOLOCK) "
	xSql = xSql & "            ON TBL_FDB商品関連.業者CD     = M_FDB商品関連.業者CD "
	xSql = xSql & "           AND TBL_FDB商品関連.企業CD     = M_FDB商品関連.企業CD "
	xSql = xSql & "           AND TBL_FDB商品関連.業者食材CD = M_FDB商品関連.業者食材CD "
	xSql = xSql & "       ) M_FDB商品関連 "
	xSql = xSql & "    ON WM_FDB商品情報条件設定_商品設定.業者CD                     = M_FDB商品関連.変換業者CD "
	xSql = xSql & "   AND WM_FDB商品情報条件設定_商品設定.メーカーコード             = M_FDB商品関連.メーカーコード "
	xSql = xSql & "   AND WM_FDB商品情報条件設定_商品設定.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
	xSql = xSql & "   AND WM_FDB商品情報条件設定_商品設定.共通商品コード             = M_FDB商品関連.共通商品コード "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品情報_商品基本他 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品関連.変換業者CD                 = M_FDB商品情報_商品基本他.業者CD "
	xSql = xSql & "   AND M_FDB商品関連.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
	xSql = xSql & "   AND M_FDB商品関連.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品関連.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
	'▼M_FDB商品情報関連_企業をM_FDB商品関連_企業として Join▼
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品関連_企業 WITH(NOLOCK)"
	xSql = xSql & "    ON WM_FDB商品情報条件設定_商品設定.業者CD                     = M_FDB商品関連_企業.企業CD"'←◇企業登録の商品は企業CDJoin
	xSql = xSql & "   AND WM_FDB商品情報条件設定_商品設定.メーカーコード             = M_FDB商品関連_企業.メーカーコード"
	xSql = xSql & "   AND WM_FDB商品情報条件設定_商品設定.メーカープライベートコード = M_FDB商品関連_企業.メーカープライベートコード"
	xSql = xSql & "   AND WM_FDB商品情報条件設定_商品設定.共通商品コード             = M_FDB商品関連_企業.共通商品コード"
	xSql = xSql & "   AND M_FDB商品関連_企業.企業CD = " & aplngKigyoCD
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品情報_商品基本他_企業 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品関連_企業.企業CD                     = M_FDB商品情報_商品基本他_企業.企業CD "
	xSql = xSql & "   AND M_FDB商品関連_企業.メーカーコード             = M_FDB商品情報_商品基本他_企業.メーカーコード "
	xSql = xSql & "   AND M_FDB商品関連_企業.メーカープライベートコード = M_FDB商品情報_商品基本他_企業.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品関連_企業.共通商品コード             = M_FDB商品情報_商品基本他_企業.共通商品コード "
	'▽▼公開商品▼▽
	xSql = xSql & "  LEFT JOIN (SELECT "
	xSql = xSql & "				max(企業CD) as 企業CD "
	xSql = xSql & "				, M_FDB公開商品.メーカーコード "
	xSql = xSql & "             , M_FDB公開商品.メーカープライベートコード "
	xSql = xSql & "             , M_FDB公開商品.共通商品コード "
	xSql = xSql & "          FROM M_FDB公開商品 WITH(NOLOCK) "
	xSql = xSql & "         WHERE M_FDB公開商品.企業CD = " & aplngKigyoCD
	xSql = xSql & "            OR M_FDB公開商品.企業CD = 0 "
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               M_FDB公開商品.メーカーコード "
	xSql = xSql & "             , M_FDB公開商品.メーカープライベートコード "
	xSql = xSql & "             , M_FDB公開商品.共通商品コード "
	xSql = xSql & "       ) M_FDB公開商品"
	xSql = xSql & "   ON (M_FDB公開商品.企業CD = 0 OR M_FDB公開商品.企業CD = " & aplngKigyoCD & ")"
	xSql = xSql & "   AND WM_FDB商品情報条件設定_商品設定.メーカーコード             = M_FDB公開商品.メーカーコード "
	xSql = xSql & "   AND WM_FDB商品情報条件設定_商品設定.メーカープライベートコード = M_FDB公開商品.メーカープライベートコード "
	xSql = xSql & "   AND WM_FDB商品情報条件設定_商品設定.共通商品コード             = M_FDB公開商品.共通商品コード "
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "       M_FDB商品情報_商品基本他 M_FDB商品情報_商品基本他_公開 WITH(NOLOCK) "
	xSql = xSql & "    ON WM_FDB商品情報条件設定_商品設定.業者CD   = M_FDB商品情報_商品基本他_公開.業者CD "
	xSql = xSql & "   AND M_FDB公開商品.メーカーコード             = M_FDB商品情報_商品基本他_公開.メーカーコード "
	xSql = xSql & "   AND M_FDB公開商品.メーカープライベートコード = M_FDB商品情報_商品基本他_公開.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB公開商品.共通商品コード             = M_FDB商品情報_商品基本他_公開.共通商品コード "	
	'◇◆◇◆　WHERE句　◆◇◆◇
	xSql = xSql	&	" Where		WM_FDB商品情報条件設定_商品設定.SESSIONID		='"	&	Session.SessionID & "'"
	xSql = xSql	&	" and		WM_FDB商品情報条件設定_商品設定.作成日時		='"	&	Request("hidCreateData") & "'"
	xSql = xSql	&	" Order by "
	xSql = xSql &	"  WM_FDB商品情報条件設定_商品設定.メーカーコード "
	xSql = xSql	&	" ,WM_FDB商品情報条件設定_商品設定.メーカープライベートコード "
	xSql = xSql	&	" ,WM_FDB商品情報条件設定_商品設定.共通商品コード "
	xSql = xSql	&	" ,WM_FDB商品情報条件設定_商品設定.企業登録フラグ "
	xSql = xSql	&	" ,WM_FDB商品情報条件設定_商品設定.業者CD "
	
	apstrResult = cfMkArraySearchData(xSQL,xSelectItemCnt,xSelectItemTbl,false)
	
	call cfCloseDatabase
	
%>
<%if Request("hidPhase") = "1" and agintAlldeleteflg = 1 then%>
<body onload="parent.fraselect_item.frmSelectGoodsNew.submit()" onunload="ajShouhinInfoWindowChk()">
<%else%>
<%'■商品情報が検索されている際ボタンを使用可にする■%>
<body onload="if (parent.fraselect_item.alldata != undefined){parent.fraselect_item.ajAllabled();}" onunload="ajShouhinInfoWindowChk()">
<%end if%>
<form action="update_goods.asp" method="POST" name="frmUpdateReloadGoods" target="fraupdate_item">
<table border="0" align="center" width="305px">
	<tr>
		<td align="right">
			&nbsp;
		</td>
		<td align="right">
			<Input type="button" value="登録" name="TourokuButton" onclick="if(confirm('登録してもよろしいですか？')==true){ajAllDisabled(),frmTouroku.submit()}" style="width:65px;background-color:tomato;color:white;">
		</td>
	</tr>
	<tr height="33px">
		<td align="left" style="font-size:25">
			<strong>||非公開商品一覧</strong>
		</td>
		<td align="right">
			<Input type="button" name="ZenKaijoButton" value="全削除" onclick="if(ajChangePhaseAllKaijo()==true){ajAllDisabled();frmUpdateReloadGoods.submit();}">
		</td>
	</tr>
</table>
<table border="1" align="center" width="305px" bordercolor="black">
	<tr class="tdHead font01" >
		<td width="*" align="center" style="font-size:13">
			商品名称
		</td>
		<td width="40px" align="center" style="font-size:13">
			選択
		</td>
	</tr>
</table>
<table border="1" align="center" width="305px" bordercolor="black">
<%call afSetWMSentakuShohin()%>
<table border="0" align="center" width="305px">
	<tr height="28px">
		<td align="right">
			<Input type="button" name="ZenKaijoButton" value="全削除" onclick="if(ajChangePhaseAllKaijo()==true){ajAllDisabled();frmUpdateReloadGoods.submit();}">
		</td>
	</tr>
	<tr>
		<td align="right">
			<Input type="button" value="登録" name="TourokuButton" onclick="if(confirm('登録してもよろしいですか？')==true){ajAllDisabled(),frmTouroku.submit()}" style="width:65px;background-color:tomato;color:white;">
		</td>
	</tr>
</table>
		<%'Phase%>
		<input type="hidden" name="hidPhase" value="0" >
		<%'その他%>
		<input type="hidden" name="hidCreateData"		value="<%=Request("hidCreateData")%>"		>
		<input type="hidden" name="hidShoriTblflg"		value="<%=Request("hidShoriTblflg")%>"		>
		<input type="hidden" name="hidHikoukaiShoriflg" value="<%=Request("hidHikoukaiShoriflg")%>"	>
		<input type="hidden" name="hidShokaiflg"		value="<%=Request("hidShokaiflg")%>"		>
		<input type="hidden" name="hidPatternID"		value="<%=Request("hidPatternID")%>"		>
		<%'■登録情報■%>
		<input type="hidden" name="hidDelphaseflg"		>
		<input type="hidden" name="hidKigyoTourokuflg"	>
		<input type="hidden" name="hidItemName"			>
		<input type="hidden" name="hidKigyoGyoushaCd"	>
		<input type="hidden" name="hidMakerCd"			>
		<input type="hidden" name="hidMakerprvCd"		>
		<input type="hidden" name="hidCommonCd"			>
		<%'■Search■%>
		<input type="hidden" name="txtMakerCDFr"		value="<%=Request("txtMakerCDFr")%>"		>
		<input type="hidden" name="txtMakerCDTo"		value="<%=Request("txtMakerCDTo")%>"		>
		<input type="hidden" name="txtMakerPrivateCDFr"	value="<%=Request("txtMakerPrivateCDFr")%>"	>
		<input type="hidden" name="txtMakerPrivateCDTo"	value="<%=Request("txtMakerPrivateCDTo")%>"	>
		<input type="hidden" name="txtCommonGoodsCDFr"	value="<%=Request("txtCommonGoodsCDFr")%>"	>
		<input type="hidden" name="txtCommonGoodsCDTo"	value="<%=Request("txtCommonGoodsCDTo")%>"	>
		<input type="hidden" name="hidMakerName"		value="<%=Request("hidMakerName")%>"		>
		<input type="hidden" name="txtShohinName"		value="<%=Request("txtShohinName")%>"		>
		<input type="hidden" name="txtKFoodCDFr"		value="<%=Request("txtKFoodCDFr")%>"		>
		<input type="hidden" name="txtKFoodCDTo"		value="<%=Request("txtKFoodCDTo")%>"		>
		<input type="hidden" name="txtShokuzaiName"		value="<%=Request("txtShokuzaiName")%>"		>
		<input type="hidden" name="selSiire"			value="<%=Request("selSiire")%>"			>
		<input type="hidden" name="hidTishoTenpo"		value="<%=Request("hidTishoTenpo")%>"		>
	</form>
<form target="fraMeisai" action="meisai.asp" name="frmTouroku">
	<%'■商品情報■%>
	<Input type="hidden" name="InsertComplete"	value="1">
	<input type="hidden" name="hidShoriTblflg"	value="<%=Request("hidShoriTblflg")%>"	>
	<input type="hidden" name="hidCreateData"	value="<%=Request("hidCreateData")%>"	>
	<input type="hidden" name="hidTishoTenpo"	value="<%=Request("hidTishoTenpo")%>"	>
</form>
</body>
</html>
<%end sub%>
<%
Sub asAllKaijo()
'************************************************************************
'*  関数名　　: afMakeWMSentaku() 
'*  版数　　　: 001
'*  機能概要　: カテゴリー項目ボタンを表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************

	on error resume next
	'■初期化■
	agintAlldeleteflg = 0

	Dim xShoriTbl
	'処理するテーブルを選択
	xShoriTbl = " WM_FDB商品情報条件設定_商品設定 "
	xSql =			" Delete " & xShoriTbl
	xSql = xSql	&	" Where	SessionID					=	'"	& Session.SessionID & "'"
	xSql = xSql	&	" and	作成日時					=	'"	& Request("hidCreateData") & "'"
	objConn.execute xSQL
	If ERR.NUMBER = 0 Then
		xSql = " Select CAST(@@ROWCOUNT As varchar) "
		objRS.Open xSql,objConn
		if not objRS.EOF then
			if objRS(0) > 0 then
				agintAlldeleteflg =1
			end if
		end if
	Else
	'ｴﾗｰﾛｸﾞ
		Call csOutputLogTxt(err.number, "afMakeWMSentakuShohin(vbscriptConst.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit Sub
	End If
End Sub
%>