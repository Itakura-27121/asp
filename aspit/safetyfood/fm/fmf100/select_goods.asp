<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<!--#INCLUDE FILE="../fmf050/vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名　  : select_goods.asp
'*  版数　　　　　: 002 
'*  機能概要　　　: 商品選択画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/11/4  新規作成  by Seike
'*				  : 2014/07/02 afFDBdataSearch2:ﾊﾟﾗﾒｰﾀ4追加　by 樋野
'*				  : 2014/07/02 「非公開商品制御」選択時の不具合を修正　by 末永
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
    //■次ページへ移動■
    function afMovePage(apHyoujiKensu, apintPage) {
        //■画面のボタンを制御■
        ajAllDisabled();
        //■fraupdate_itemのボタンを制御■
        parent.fraupdate_item.ajAllDisabled();
        document.nextdata.hidKensakuHoukou.value = 1;
        document.nextdata.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
        document.nextdata.submit();
    }
    //■前ページへ移動■
    function afMovePageMAE(apHyoujiKensu, apintPage) {
        //■画面のボタンを制御■
        ajAllDisabled();
        //■fraupdate_itemのボタンを制御■
        parent.fraupdate_item.ajAllDisabled();
        document.beforedata.hidKensakuHoukou.value = 2;
        document.beforedata.hidRcdNumber.value = apHyoujiKensu * (apintPage);
        document.beforedata.submit();
    }

    function ajAllDisabled() {
        var xTxt
        var xloop
        var xloopNumber
        xTxt = document.frmSelectGoodsNew.Tuikabutton
        //■追加ボタンがひとつでも定義されている時だけ■
        if (xTxt != undefined) {
            if (xTxt.length != undefined) {
                xloopNumber = xTxt.length
                for (xloop = 0; xloop < xloopNumber; xloop++) {
                    xTxt[xloop].disabled = true;
                }
            } else {
                xTxt.disabled = true;
            }
        }
        //■全選択ボタンは必ず2つ■
        document.frmSelectGoodsNew.ZensentakuButton0.disabled = true;
        document.frmSelectGoodsNew.ZensentakuButton1.disabled = true;
        //■ページセレクトは一つ■
        document.frmSelectGoodsNew.selxPagefirst.disabled = true;

        if (document.frmSelectGoodsNew.NextButton != undefined) {
            document.frmSelectGoodsNew.NextButton.disabled = true;
        }
        if (document.frmSelectGoodsNew.BeforeButton != undefined) {
            document.frmSelectGoodsNew.BeforeButton.disabled = true;
        }

        return true;
    }

    function ajAllabled() {
        var xTxt
        var xloop
        var xloopNumber
        xTxt = document.frmSelectGoodsNew.Tuikabutton
        //■追加ボタンがひとつでも定義されている時だけ■
        if (xTxt != undefined) {
            if (xTxt.length != undefined) {
                xloopNumber = xTxt.length;
                for (xloop = 0; xloop < xloopNumber; xloop++) {
                    xTxt[xloop].disabled = false;
                }
            } else {
                xTxt.disabled = false;
            }
        }
        //■全選択ボタンは必ず2つ■
        if (document.frmSelectGoodsNew.ZensentakuButton0 != undefined) {
            document.frmSelectGoodsNew.ZensentakuButton0.disabled = false;
        }
        if (document.frmSelectGoodsNew.ZensentakuButton1 != undefined) {
            document.frmSelectGoodsNew.ZensentakuButton1.disabled = false;
        }        
        //■ページセレクトは一つ■
        if (document.frmSelectGoodsNew.selxPagefirst != undefined) {
            document.frmSelectGoodsNew.selxPagefirst.disabled = false;
        }        

        if (document.frmSelectGoodsNew.NextButton != undefined) {
            document.frmSelectGoodsNew.NextButton.disabled = false;
        }
        if (document.frmSelectGoodsNew.BeforeButton != undefined) {
            document.frmSelectGoodsNew.BeforeButton.disabled = false;
        }

        return true;
    }

    function ajNextSubmit() {
        //■画面のボタンを制御■
        ajAllDisabled();
        //■fraupdate_itemのボタンを制御■
        parent.fraupdate_item.ajAllDisabled();
        //■次へサブミット■
        nextdata.submit();
    }
    function ajBeforeSubmit() {
        //■画面のボタンを制御■
        ajAllDisabled();
        //■fraupdate_itemのボタンを制御■
        parent.fraupdate_item.ajAllDisabled();
        //■前へサブミット■
        beforedata.submit();
    }
    function ajAlldataSubmit() {
        //■画面のボタンを制御■
        ajAllDisabled();
        //■データ変更フラグ立て■
        ajSetDataChangeflg();
        //■fraupdate_itemのボタンを制御■
        parent.fraupdate_item.ajAllDisabled();
        //■全選択用フェーズの設定■
        parent.fraupdate_item.frmUpdateReloadGoods.hidPhase.value = 2;
        //■全選択サブミット■
        alldata.submit()
    }

    //ブラウザの戻るボタンを無効化
    history.forward(); 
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
	Dim xMakercdfrom		'メーカーコードfrom
	Dim xMakercdto			'メーカーコードto
	Dim xMakerprvcdfrom		'メーカープライベートコードfrom
	Dim xMakerprvcdto		'メーカープライベートコードto
	Dim xCommoncdfrom		'共通商品コードfrom
	Dim xCommoncdto			'共通商品コードto
	Dim xMakerName			'メーカー名
	Dim xItemName			'商品名
	Dim xItemcdfrom			'企業食材コードfrom
	Dim xItemcdto			'企業食材コードto
	Dim xFoodName			'企業食材名称
	Dim xMatchNumber		'
	Dim xMatchflg			'
	Dim xPagelast			'
	Dim xShoriTbl			'
	Dim agintResultFlg		'
	Dim agHyoziKensu		'
	Dim agintRcdNum			'
	Dim agintTotalData		'
	Dim agvalTblData()		'
	Dim xPhase				'
	
	Dim agintInsertflg		'全選択実行フラグ

	Dim xMatchingCnt
	Dim xMatchingTbl()

	Const P_CON_HYOUZIKENSU = 20

	'▼表示件数▼
	agHyoziKensu=P_CON_HYOUZIKENSU

	xPhase = Request("hidPhase")
	
	call Main()

sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub

	if cfConnectDatabase = false then	'DB接続
		Call csOutputLogTxt(err.number, "Main(select_goods.asp.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf100")
		call asDisplayMsg(99)
		exit Sub
	end if

	select case xPhase
	case "0"	'HTML表示
		'■Wkに商品を登録■
		call afMakeWMSentakuShohin(1,Request("hidKigyoTourokuflg"),Request("hidItemName"),Request("hidKigyoGyoushaCd"),Request("hidMakerCd"),Request("hidMakerprvCd"),Request("hidCommonCd"))
		'■wkから商品情報の取得■
		if asMakeWkShohin = true then
			call asSelectMatching
			call asMakeHTML
		end if
	case "1"	'■Search_item■
		'☆★☆★☆fmf050のvbscriptよりWM_FDB商品情報作成☆★☆★☆
		if Request("hidStartflg") <> "1" then
			if afFDBdataSearch2(Session("wk_ComCd"), Session("BrcCD"), Request("hidCreateData"), " ") = false then
		        call csOutputLogTxt(err.number, "main(select_goods.asp):WM_FDB商品情報作成に失敗しました。", "Error","fmf100")
		        call asErrorHTML(SQL_NG)			
			end if
		end if
		'☆★☆★☆fmf050のvbscriptよりWM_FDB商品情報作成☆★☆★☆
		'■wkから商品情報の取得■
		if asMakeWkShohin = true then
			call asSelectMatching
			call asMakeHTML
		end if
	case "2"
	'■次へ、前へ押下時■
		if asMakeWkShohin = true then
			call asSelectMatching
			call asMakeHTML
		end if
	case "3"
		if asMakeWkShohin = true then
			call asAllSentaku
			call asSelectMatching
			call asMakeHTML
		end if
	end select
	
end Sub
%>

<%
Sub asMakeHTML
'************************************************************************
'*  関数名　　: Sub asMakeHTML()
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/4 Rev 9.11.4 新規作成  by Seike
'************************************************************************
%>
<%if xPhase = "3" and agintInsertflg = 1 then%>
<body onload="parent.fraupdate_item.frmUpdateReloadGoods.submit()" onunload="ajShouhinInfoWindowChk()">
<%else%>
<body onload="ajAllabled();" onunload="ajShouhinInfoWindowChk()">
<%end if%>
<center>
<%if agintTotalData <> "" and agintTotalData <> "0" then%>
<%
if agintResultFlg =BUTTON_BOTH or agintResultFlg = BUTTON_BACK then
	Call asEditBack
end if	
if agintResultFlg = BUTTON_BOTH or agintResultFlg = BUTTON_NEXT then
	Call asEditNext
end if
call asEditALL%>
<form action="select_goods.asp" method="POST" name="frmSelectGoodsNew" target="fraselect_item">
<table border="0" align="center" width="305px">
	<tr>
		<td align="left" style="font-size:25">
			<strong>||商品選択</strong>
		</td>
		<td align="right">
			<Input type="button" name="ZensentakuButton0" value="全選択" onclick="ajAlldataSubmit();">
		</td>
	</tr>
</table>
<table align="center" CELLSPACING=0 CELLPADDING=0 width="305px">
	<tr>
		<td width="45px" valign="bottom">
		<%if agintResultFlg = BUTTON_BOTH or agintResultFlg = BUTTON_BACK then%>
				<input type="button" onclick="ajBeforeSubmit();"value="前へ" style="width:45px;" name="BeforeButton">
		<%end if%>
		</td>
		<td>
		<table border="1" align="center" bordercolor="black" CELLPADDING=0 width="215px">
			<tr class="tdHead font01">
				<td align="center">
					<table CELLSPACING=0 CELLPADDING=0>
						<tr class="tdHead font01">
							<td align="center" style="font-size:13;font-color:'white';">
								件数:
								<strong><% = agintTotalData %></strong>
								件
								<% if agintResultFlg <> BUTTON_BACK then%>
									（&nbsp;<select name="selxPagefirst" onChange="afMovePage(<%=agHyoziKensu%>,this.value);">
								<%else%>
									（&nbsp;<select name="selxPagefirst" onChange="afMovePageMAE(<%=agHyoziKensu%>,this.value);">
								<%end if%>
									<%	For xidx = 1 To CLng((CLng(agintTotalData) + agHyoziKensu - 1) \ agHyoziKensu) 
											If xidx = CLng(agintRcdNum / agHyoziKensu + 1) Then	
									%>			<option value="<%=xidx%>" selected><%=xidx%></option>
									<%		Else %>
												<option value="<%=xidx%>"><%=xidx%></option>
									<%		End If %>
								<%	Next %>
									</select>&nbsp;/ <% = (Clng(agintTotalData)+agHyoziKensu-1)\agHyoziKensu %>ページ)
							</td>
						</tr>
					</table>
				</td>
			</tr>
		</table>
		</td>
		<td width="45px" valign="bottom">
		<%if agintResultFlg =BUTTON_BOTH or agintResultFlg = BUTTON_NEXT then%>
			<input type="button" onclick="ajNextSubmit();"value="次へ" style="width:45px;" name="NextButton">
		<%end if%>
		</td>
	</tr>
</table>
<table border="1" align="center" bordercolor="black" width="305px">
	<tr class="tdHead font01">
		<td width="*" align="center" style="font-size:13">
			商品名称
		</td>
		<td width="40px" align="center" style="font-size:13">
			選択
		</td>
	</tr>
</table>
<table border="1" align="center" bordercolor="black" width="305px">
<%
	if ubound(agvalTblData,2) < agHyoziKensu then
		agHyoziKensu=ubound(agvalTblData,2)+1
	end if
	for xIdx=0 To agHyoziKensu-1%>
		<tr height="25px" class="tdData">
			<td width="*" style="word-break:break-all;font-size:13" >
				<a href="javascript:asShouhinInfoWindowOpen('<%=agvalTblData(0,xIdx)%>','<%=agvalTblData(2,xIdx)%>','<%=agvalTblData(3,xIdx)%>','<%=agvalTblData(4,xIdx)%>','<%=agvalTblData(5,xIdx)%>')">
				<%if agvalTblData(1,xIdx) <>"" then%>
					<%=agvalTblData(1,xIdx)%>
				<%else%>
					&nbsp;
				<%end if%>
				</a>
			</td>
			<td width="40px">
			<%xMatchflg=0	'■初期化■%>
			<%'■Wkにあるかどうかをマッチングする■%>
			<%for xMatchNumber =0 to xMatchingCnt-1%>
				<%if (cstr(agvalTblData(2,xIdx)) = cstr(xMatchingTbl(2,xMatchNumber))) and (cstr(agvalTblData(3,xIdx))=cstr(xMatchingTbl(3,xMatchNumber))) and ( cstr(agvalTblData(4,xIdx))=cstr(xMatchingTbl(4,xMatchNumber))) and (cstr(agvalTblData(5,xIdx)) = cstr(xMatchingTbl(5,xMatchNumber)))then%>
					<%xMatchflg = 1%>
				<%end if%>
			<%next%>
			<%if xMatchflg = 1 then%>
				<%'■Wkにあった場合半角スペース■%>
				&nbsp;
			<%else%>
				<%'■Wkにない場合のみ追加ボタン■%>
				<Input align="center" name="Tuikabutton" type="button" value="追加" name="<%=agvalTblData(2,xIdx)%>" onclick="ajSetDataChangeflg();asBtnVisiblefalse(this),
				asSetSelectGoodsSentaku('<%=agvalTblData(0,xIdx)%>','<%=agvalTblData(1,xIdx)%>','<%=agvalTblData(2,xIdx)%>','<%=agvalTblData(3,xIdx)%>','<%=agvalTblData(4,xIdx)%>','<%=agvalTblData(5,xIdx)%>');
				parent.fraupdate_item.frmUpdateReloadGoods.submit();">
			<%end if%>
			</td>
		</tr>
	<%next%>
</table>
<table border="0" align="center" width="305px">
		<td align="right">
			<Input type="button" name="ZensentakuButton1" value="全選択" onclick="ajAlldataSubmit();">
		</td>
	</tr>
</table>
<%
end if
%>
<%if agintTotalData = "" or agintTotalData = "0" then%>
<form action="select_goods.asp" method="POST" name="frmSelectGoodsNew" target="fraselect_item">
<%end if%>
			<%'Phase%>
			<input type="hidden" name="hidPhase"			value="0" >
			<Input type="hidden" name="hidUpdatedate">
			<Input type="hidden" name="hidUpdateflg"		value="1">
			<input type="hidden" name="hidStartflg"		value="<%=Request("hidStartflg")%>"		>
			<%'その他%>
			<input type="hidden" name="hidCreateData"		value="<%=Request("hidCreateData")%>">
			<input type="hidden" name="hidShoriTblflg"		value="<%=Request("hidShoriTblflg")%>">
			<input type="hidden" name="hidShokaiflg"		value="<%=Request("hidShokaiflg")%>">
			<input type="hidden" name="hidPatternID"		value="<%=Request("hidPatternID")%>">
			<input type="hidden" name="hidHikoukaiShoriflg"	value="<%=Request("hidHikoukaiShoriflg")%>">
			<%'Update_Goods%>
			<input type="hidden" name="hidKigyoTourokuflg">
			<input type="hidden" name="hidItemName">
			<input type="hidden" name="hidKigyoGyoushaCd" >
			<input type="hidden" name="hidMakerCd">
			<input type="hidden" name="hidMakerprvCd">
			<input type="hidden" name="hidCommonCd">
			<%'Search_Goods%>
			<input type="hidden" name="txtMakerCDFr"		value="<%=Request("txtMakerCDFr")%>"		>
			<input type="hidden" name="txtMakerCDTo"		value="<%=Request("txtMakerCDTo")%>"		>
			<input type="hidden" name="txtMakerPrivateCDFr"	value="<%=Request("txtMakerPrivateCDFr")%>"	>
			<input type="hidden" name="txtMakerPrivateCDTo"		value="<%=Request("txtMakerPrivateCDTo")%>"		>
			<input type="hidden" name="txtCommonGoodsCDFr"		value="<%=Request("txtCommonGoodsCDFr")%>"		>
			<input type="hidden" name="txtCommonGoodsCDTo"		value="<%=Request("txtCommonGoodsCDTo")%>"		>
			<input type="hidden" name="hidMakerName"		value="<%=Request("hidMakerName")%>"		>
			<input type="hidden" name="txtShohinName"			value="<%=Request("txtShohinName")%>"			>
			<input type="hidden" name="txtKFoodCDFr"		value="<%=Request("txtKFoodCDFr")%>"		>
			<input type="hidden" name="txtKFoodCDTo"			value="<%=Request("txtKFoodCDTo")%>"			>
			<input type="hidden" name="txtShokuzaiName"			value="<%=Request("txtShokuzaiName")%>"			>
			<input type="hidden" name="selSiire"			value="<%=Request("selSiire")%>"			>
			<input type="hidden" name="hidTishoTenpo"		value="<%=Request("hidTishoTenpo")%>"		>
			<input type="hidden" name="hidRcdNumber"		value="<%=agintRcdNum%>">
			<input type="hidden" name="hidKensakuHoukou"	value="0">
		</form>
	</center>
	</body>
</html>
<%end sub%>

<%
function asMakeWkShohin()
'************************************************************************
'*  関数名　　: asMakeWkShohin() 
'*  版数　　　: 001
'*  機能概要　: Wk商品選択
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
	asMakeWkShohin=false

	if Request("hidStartflg") <> "1" then
		xSql =			" Select distinct "
		xSql = xSql	&	"				WM_FDB商品情報.企業登録フラグ "
		xSql = xSql	&	" ,				WM_FDB商品情報.商品名 "
		'xSql = xSql	&	" ,				case when FDBFLG = 0 then 業者CD else 0 end as 業者CD"
		xSql = xSql	&	" ,				WM_FDB商品情報.商品情報業者CD as 業者CD"
		xSql = xSql	&	" ,				WM_FDB商品情報.メーカーコード "
		xSql = xSql	&	" ,				WM_FDB商品情報.メーカープライベートコード "
		xSql = xSql	&	" ,				WM_FDB商品情報.共通商品コード "
		xSql = xSql	&	" from WM_FDB商品情報 "
		xSql = xSql	&	" Where  	SESSIONID		='"	&	Session.SessionID & "'"
		xSql = xSql	&	" and		作成日時		='"	&	Request("hidCreateData") & "'"
		xSql = xSql	&	" Order by "
		xSql = xSql &	" WM_FDB商品情報.メーカーコード, WM_FDB商品情報.メーカープライベートコード, WM_FDB商品情報.共通商品コード, WM_FDB商品情報.企業登録フラグ "
		'xSql = xSql	&	" , case when FDBFLG = 0 then 業者CD else 0 end "
		xSql = xSql	&	" , 業者CD "
		agintRcdNum=Request("hidRcdNumber")

		agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),agHyoziKensu,agintRcdNum,agintTotalData,agvalTblData,false)
		select case agintResultFlg
		case SQL_DATA_NONE
		'□■　データ無し処理時は処理続行　■□
			call asDisplayMsg(10)
			asMakeWkShohin=true
			exit function
		case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			call asDisplayMsg(11)
			call cfCloseDatabase
			exit function
		case SQL_NG
		'DBエラー時の処理
			Call csOutputLogTxt(err.number, "asMakeWkShohin(select_goods.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf100")
			call asDisplayMsg(99)
			call cfCloseDatabase
			exit function
		end select
	else
		agHyoziKensu=0
		agintRcdNum=0
	end if
	
	asMakeWkShohin=true

End function
%>

<%
Sub asEditBack()
'************************************************************************
'*  関数名　　: asEditBack 
'*  版数　　　: 001
'*  機能概要　: 前へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by Seike
'************************************************************************
	'HTML作成
%>
	<form action="select_goods.asp" method="post" name="beforedata" target="fraselect_item">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<%'Phase%>
		<input type="hidden" name="hidPhase"			value="2" >
		<Input type="hidden" name="hidUpdatedate">
		<Input type="hidden" name="hidUpdateflg"		value="1">
		<%'その他%>
		<input type="hidden" name="hidCreateData"		value="<%=Request("hidCreateData")%>">
		<input type="hidden" name="hidShoriTblflg"		value="<%=Request("hidShoriTblflg")%>">
		<input type="hidden" name="hidShokaiflg"		value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidPatternID"		value="<%=Request("hidPatternID")%>">
		<input type="hidden" name="hidHikoukaiShoriflg"	value="<%=Request("hidHikoukaiShoriflg")%>">
		<%'Update_Goods%>
		<input type="hidden" name="hidKigyoTourokuflg">
		<input type="hidden" name="hidItemName">
		<input type="hidden" name="hidKigyoGyoushaCd" >
		<input type="hidden" name="hidMakerCd">
		<input type="hidden" name="hidMakerprvCd">
		<input type="hidden" name="hidCommonCd">
		<%'Search_Goods%>
		<input type="hidden" name="txtMakerCDFr"			value="<%=Request("txtMakerCDFr")%>"		>
		<input type="hidden" name="txtMakerCDTo"			value="<%=Request("txtMakerCDTo")%>"		>
		<input type="hidden" name="txtMakerPrivateCDFr"		value="<%=Request("txtMakerPrivateCDFr")%>"	>
		<input type="hidden" name="txtMakerPrivateCDTo"		value="<%=Request("txtMakerPrivateCDTo")%>"	>
		<input type="hidden" name="txtCommonGoodsCDFr"		value="<%=Request("txtCommonGoodsCDFr")%>"	>
		<input type="hidden" name="txtCommonGoodsCDTo"		value="<%=Request("txtCommonGoodsCDTo")%>"	>
		<input type="hidden" name="hidMakerName"			value="<%=Request("hidMakerName")%>"		>
		<input type="hidden" name="txtShohinName"			value="<%=Request("txtShohinName")%>"		>
		<input type="hidden" name="txtKFoodCDFr"			value="<%=Request("txtKFoodCDFr")%>"		>
		<input type="hidden" name="txtKFoodCDTo"			value="<%=Request("txtKFoodCDTo")%>"		>
		<input type="hidden" name="txtShokuzaiName"			value="<%=Request("txtShokuzaiName")%>"		>
		<input type="hidden" name="selSiire"				value="<%=Request("selSiire")%>"			>
		<input type="hidden" name="hidTishoTenpo"			value="<%=Request("hidTishoTenpo")%>"		>
	</form>
<%
End Sub
%>

<%
Sub asEditNext()
'************************************************************************
'*  関数名　　: asEditNext 
'*  版数　　　: 001
'*  機能概要　: 次へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by Seike
'************************************************************************
	'HTML作成
%>
	<form action="select_goods.asp" method="post" name="nextdata" target="fraselect_item">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<%'Phase%>
		<input type="hidden" name="hidPhase"			value="2" >
		<Input type="hidden" name="hidUpdatedate">
		<Input type="hidden" name="hidUpdateflg"		value="1">
		<%'その他%>
		<input type="hidden" name="hidCreateData"		value="<%=Request("hidCreateData")%>">
		<input type="hidden" name="hidShoriTblflg"		value="<%=Request("hidShoriTblflg")%>">
		<input type="hidden" name="hidShokaiflg"		value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidPatternID"		value="<%=Request("hidPatternID")%>">
		<input type="hidden" name="hidHikoukaiShoriflg"	value="<%=Request("hidHikoukaiShoriflg")%>">
		<%'Update_Goods%>
		<input type="hidden" name="hidKigyoTourokuflg">
		<input type="hidden" name="hidItemName">
		<input type="hidden" name="hidKigyoGyoushaCd" >
		<input type="hidden" name="hidMakerCd">
		<input type="hidden" name="hidMakerprvCd">
		<input type="hidden" name="hidCommonCd">
		<%'Search_Goods%>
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
<%
End Sub
%>

<%
Sub asEditALL()
'************************************************************************
'*  関数名　　: asEditALL 
'*  版数　　　: 001
'*  機能概要　: 全選択
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by Seike
'************************************************************************
	'HTML作成
%>
	<form action="select_goods.asp" method="post" name="alldata" target="fraselect_item">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum-P_CON_HYOUZIKENSU%>">
		
		<%'Phase%>
		<input type="hidden" name="hidPhase"			value="3" >
		<Input type="hidden" name="hidUpdatedate">
		<Input type="hidden" name="hidUpdateflg"		value="1">
		<%'その他%>
		<input type="hidden" name="hidCreateData"		value="<%=Request("hidCreateData")%>">
		<input type="hidden" name="hidShoriTblflg"		value="<%=Request("hidShoriTblflg")%>">
		<input type="hidden" name="hidShokaiflg"		value="<%=Request("hidShokaiflg")%>">
		<input type="hidden" name="hidPatternID"		value="<%=Request("hidPatternID")%>">
		<input type="hidden" name="hidHikoukaiShoriflg"	value="<%=Request("hidHikoukaiShoriflg")%>">
		<%'Update_Goods%>
		<input type="hidden" name="hidKigyoTourokuflg">
		<input type="hidden" name="hidItemName">
		<input type="hidden" name="hidKigyoGyoushaCd" >
		<input type="hidden" name="hidMakerCd">
		<input type="hidden" name="hidMakerprvCd">
		<input type="hidden" name="hidCommonCd">
		<%'Search_Goods%>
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
<%
End Sub
%>

<%
Sub asAllSentaku()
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
	Dim xidx
	Dim xShoriTbl
	'■初期化■
	agintInsertflg = 0
	
	'処理するテーブルを選択
	xShoriTbl = " WM_FDB商品情報条件設定_商品設定 "
	xSql=""
	for xidx= 0 to ubound(agvalTblData,2)
		xSql = " Insert into " & xShoriTbl
		xSql = xSql	&	" (SessionID,作成日時,企業登録フラグ,業者CD,メーカーコード,メーカープライベートコード,共通商品コード) "
		xSql = xSql	&	" Select	'" & Session.SessionID & "'"
		xSql = xSql	&	" ,			'" & Request("hidCreateData") & "'"
		xSql = xSql	&	" ,			'" & agvalTblData(0,xidx) & "'"
		xSql = xSql	&	" ,			'" & agvalTblData(2,xidx) & "'"
		xSql = xSql	&	" ,			'" & agvalTblData(3,xidx) & "'"
		xSql = xSql	&	" ,			'" & agvalTblData(4,xidx) & "'"
		xSql = xSql	&	" ,			'" & agvalTblData(5,xidx) & "'"
		objConn.execute xSQL
		If ERR.NUMBER = 0 Then
			'■１度でも実行実行■
			agintInsertflg = 1
		Else
			'■Key違反の時は無視(Err情報をクリア)■
			ERR.Clear
		End If
	next
	

End Sub
%>

<%
Sub asSelectMatching()
'************************************************************************
'*  関数名　　: asSelectMatching() 
'*  版数　　　: 001
'*  機能概要　: マッチング用テーブルの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
	'□■マッチングするデータが存在するなら■□
	if agintTotalData <> "" and agintTotalData <> "0" then
		'処理するテーブルを選択
		xShoriTbl = " WM_FDB商品情報条件設定_商品設定 "
		
		xSql =			" Select distinct " &	xShoriTbl & ".企業登録フラグ,case when 企業登録フラグ = 0 "
		xSql = xSql	&	" then M_FDB商品情報_商品基本他.商品名・長 "
		xSql = xSql	&	" else M_FDB商品情報_商品基本他_企業.商品名・長 end as 商品名 "
		xSql = xSql	&	" ," & xShoriTbl & ".業者CD," & xShoriTbl & ".メーカーコード," & xShoriTbl & ".メーカープライベートコード," & xShoriTbl & ".共通商品コード "
		xSql = xSql	&	" from		" & xShoriTbl
		xSql = xSql	&	" left join M_FDB商品情報_商品基本他 "
		xSql = xSql	&	" on M_FDB商品情報_商品基本他.業者CD = " & xShoriTbl & ".業者CD"
		xSql = xSql	&	" and M_FDB商品情報_商品基本他.メーカーコード = " & xShoriTbl & ".メーカーコード"
		xSql = xSql	&	" and M_FDB商品情報_商品基本他.メーカープライベートコード = " & xShoriTbl & ".メーカープライベートコード"
		xSql = xSql	&	" and M_FDB商品情報_商品基本他.共通商品コード = " & xShoriTbl & ".共通商品コード"
		xSql = xSql	&	" left join M_FDB商品情報_商品基本他_企業 "
		xSql = xSql	&	" on M_FDB商品情報_商品基本他_企業.企業CD = " & xShoriTbl & ".業者CD"
		xSql = xSql	&	" and M_FDB商品情報_商品基本他_企業.メーカーコード = " & xShoriTbl & ".メーカーコード"
		xSql = xSql	&	" and M_FDB商品情報_商品基本他_企業.メーカープライベートコード = " & xShoriTbl & ".メーカープライベートコード"
		xSql = xSql	&	" and M_FDB商品情報_商品基本他_企業.共通商品コード = " & xShoriTbl & ".共通商品コード"
		xSql = xSql	&	" Where		SESSIONID		='"	&	Session.SessionID & "'"
		xSql = xSql	&	" and		作成日時		='"	&	Request("hidCreateData") & "'"

		apstrResult = cfMkArraySearchData(xSQL,xMatchingCnt,xMatchingTbl,false)
	end if

	call cfCloseDatabase
	
	End Sub
%>