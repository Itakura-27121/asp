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
'*  ファイル名　  : search_item.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 項目絞込み画面
'*  備考　　　　　:
'*  更新履歴　　  : 2009/11/4  新規作成  by Seike
'*				  : 2010/07/12 Rev 10.7.12 カテゴリボタン(食材マスタ情報)を追加
'*										   検索条件をhidden項目として追加　by 神田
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

//-->
</script>
<%
	Dim agstrItemInfo()		'商品情報テーブル
	Dim agstrItemNumber		'商品情報アイテム数
	Dim agstrITFInfo()		'ITF情報テーブル
	Dim agstrITFNumber		'ITF情報アイテム数
	Dim agstrNaiyakuInfo()	'内訳情報テーブル
	Dim agstrImgfileInfo()	'画像添付ファイル情報テーブル
	
	Dim agstrFoodMst()		'食材ﾏｽﾀ情報テーブル
	Dim agstrFoodNumber		'食材ﾏｽﾀ情報アイテム数
	
	Dim xIdx				'Index用変数
	Dim xSql				'SQL文
	Dim xSelectItemCnt		'アイテム数
	Dim xSelectItemTbl()	'アイテムテーブル
	Dim apstrResult			'結果格納用変数
	
	Dim agstrSiireTbl()		'仕入先テーブル
	Dim agstrSiireNumber	'仕入先数

	Dim xSentaku			'
	Dim xChked				'
	Dim xChkValue			'
	Dim xChkName(5)			'
	Dim xChkidx				'
	
	Dim xChk0				'
	Dim xChk1				'
	Dim xChk2				'

	Dim ItemDispOn			'
	Dim ItemDispOff			'
	Dim ITFDispOn			'
	Dim ITFDispOff			'
	Dim NaiyakuDispOn		'
	Dim NaiyakuDispOff		'
	Dim ImgDispOn			'
	Dim ImgDispOff			'

	Dim FoodDispOn			'食材マスタ情報押下
	Dim FoodDispOff			'
	

	call Main()
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	if cfConnectDatabase = false then	'DB接続
		Call csOutputLogTxt(err.number, "Main(search_item.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf100")
		call asDisplayMsg(99)
		exit Sub
	end if
	'■カテゴリー情報を取得する■
	if afGetItemInfo =false then
		call csOutputLogTxt(err.number, "Main(search_item.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
		call asDisplayMsg(99)
		call cfCloseDatabase
		exit Sub
	end if
		
	call cfCloseDatabase

%>
<body onload="">		
<%
	'■非公開機能時■
	if Request("hidHikoukaiShoriflg") = "1" then
		'■対象選択設定■
		call asMakeSelectTenpo
	end if
%>

<form action="select_item.asp" method="POST" name="frmGotoSelect" target="fraselect_item">
	<table border="0" align="center" width="250px" height="58px">
		<tr>
		<td>&nbsp;</td><td>&nbsp;</td>
		</tr>
		<tr>
			<td align="left" style="font-size:25">
				<strong>||項目絞込設定</strong>
			</td>
			<td>&nbsp;</td>
		</tr>
	</table>
	<table border="1" align="center" width="250px" bordercolor="black">
		<tr class="tdHead font01">
			<td align="center">
				項目絞込み
			</td>
		</tr>
		<%'▼▼商品情報▼▼%>
		<tr class="tdHeadSub font01">
			<td align="left">
				商品情報
			</td>
		</tr>

		<tr class="tdData" align="center">
			<td>
				<%'■絞込み用チェックボックス作成■%>
				<%call asMakeShiborikomiCheck%>
				<%'■メインカテゴリを作成■%>
				<%call asMakeMainCtgryButton%>
				<%'■サブカテゴリを作成■%>
				<%call asMakeSubCtgryButton%>
			</td>
		</tr>
	
		<%'▼▼食材情報▼▼%>
		<%'ログイン利用者区分がメーカー以外かつ検索条件がDLパターン設定の場合のみ表示する%>
		<%if (CStr(SESSION("wk_ComType")) <> CStr(CON_MAKERKBN)) AND (CStr(Request("hidKensakuJouken")) = CStr(CON_DLPtn)) then%>
		<tr class="tdHeadSub font01">
			<td align="left">
				食材情報
			</td>
		</tr>
		<tr class="tdData" align="center">
			<td>
				<%'■メインカテゴリを作成■%>
				<%	FoodDispOn = "display:none"
					FoodDispOff	= ""			%>
				<BR>
				<a onMouseOver="window.status='食材マスタ情報';return true">
					<input type="button" style="width:200px;height:25px;background-color:<%=FoodMstbgOff%>;color:white;font-size:10pt;font-weight:bold;<%=FoodDispOff%>" 
					value="食材マスタ情報" id="FoodMstButtonOff" onclick="afchangeSubCtgry_FoodMst();">
				</a>
				<a onMouseOver="window.status='食材マスタ情報';return true">
					<input type="button" style="width:200px;height:25px;background-color:<%=FoodMstbgOn%>;color:black;font-size:10pt;font-weight:bold;<%=FoodDispOn%>" 
					value="食材マスタ情報" id="FoodMstButtonOn" onclick="afchangeSubCtgry_FoodMst();">
				</a>
				<BR>
				<BR>
				
				<%'■サブカテゴリを作成■%>
				<div	id="divFood" style="<%=FoodDispOn%>">
					<%For xIdx=0 to ubound(agstrFoodMst,2)%>
						<%
						Call asMakeFoodButton(agstrFoodMst(2,xIdx), agstrFoodMst(1,xIdx))
						%>
					<%next%>
				<BR>
				<BR>
				</div>			
			</td>
		</tr>	
		<%end if%>		
		
	</table>

	
	<%'■SearchItem押下ボタン情報■%>
	<input type="hidden" name="hidItem" value="<%=Request("hidItem")%>" >
	<input type="hidden" name="hidITF" value="<%=Request("hidITF")%>" >
	<input type="hidden" name="hidNaiyaku" value="0">
	<input type="hidden" name="hidImgfile" value="0">
	
	<%'食材ﾏｽﾀ情報%>
	<input type="hidden" name="hidFoodMst" value="<%=Request("hidFoodMst")%>" >
	
	<%'■その他必要保持情報■%>
	<input type="hidden" name="hidCreateData" value="<%=Request("hidCreateData")%>">
	<input type="hidden" name="hidShoriTblflg" value="<%=Request("hidShoriTblflg")%>">
	<input type="hidden" name="hidHikoukaiShoriflg" value="<%=Request("hidHikoukaiShoriflg")%>">
	<input type="hidden" name="hidShokaiflg" value="<%=Request("hidShokaiflg")%>">
	<input type="hidden" name="hidPatternID" value="<%=Request("hidPatternID")%>">
	
	<%'■検索条件情報■%>
	<input type="hidden" name="hidKensakuJouken" value="<%=Request("hidKensakuJouken")%>">
	
	<%'■Phase情報■%>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidTishoTenpo" value="<%=Request("rdoTaisho")%>"		>
	
	<%'■照会画面一時設定用■%>
	<input type="hidden" name="hidTorihikiCD" value="<%=Request("hidTorihikiCD")%>">
	<input type="hidden" name="hidTorihikikbn" value="<%=Request("hidTorihikikbn")%>">
	</form>
</body>
</html>
<%
end sub
%>