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
'*  ファイル名  : update_item.asp
'*  機能概要    : リストを表示
'*  備考        : FDB専用画面
'*  更新履歴    : 2008/12/18  新規作成  by Seike
'*              : 2010/07/12 Rev 10.7.12 検索条件をhidden項目として追加　by 神田
'*              : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'*              : Rev 22.1.12  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.6.8   V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<style>
body {
	height: calc(100% - 22px);
}
</style>
</head>
<%'↓文字化け対策のためheadタグ以下でinclude%>
<!--#INCLUDE FILE="vbscriptConst.asp" -->
<!--#INCLUDE FILE="javascript.asp" -->
<script language="JavaScript">
<!--
<%
	Call csFuncToHankaku
	Call csFuncChkZenkaku
%>

//ブラウザの戻るボタンを無効化
history.forward();
//■チェックに引っかからない用にする為、onloadでsubwinをPopup■
function asSetend()
{
	document.frmUpdateReload.hidendflg.value = 1;
	parent.fraselect_item.frmSelectReload.hidPhase.value=3;
}
//■全選択用フェーズの設定■
function ajChangePhaseAllSentaku()
{
	document.frmUpdateReload.hidPhase.value = 1;
	//parent.fraselect_item.frmSelectReload.hidPhase.value=3;
	parent.fraselect_item.frmSelectReload.hidPhase.value=2;

}
//■表示順の入力チェック■
function ajHyouzijunChk()
{
	var xTxt
	var xloop
	var xloopNumber
	
	xTxt = document.frmUpdateReload.txtHyouzijun
	
	if (document.frmUpdateReload.txtHyouzijun != undefined){	
		
		xloopNumber = xTxt.length		
		
		if (xloopNumber == undefined){
			
			//空白の削除
			xTxt = document.frmUpdateReload.txtHyouzijun
			for (xNumber = 0; xNumber < 3; xNumber++) {
				xTxt.value = xTxt.value.replace(" ","")
				xTxt.value = xTxt.value.replace("　","")
			}
			
			//全角を半角に変換
			cfToHankaku(xTxt);
			
			//必須入力
			if(xTxt.value==''){
				alert('表示順は必ず入力してください');
				xTxt.value=0;
				return false;
			}
			
			//英数字以外入力不可
			moto = xTxt.value;
			result = moto.search(/[^0-9 ]/)
			if (result >= 0) {
				alert('表示順は数値で入力してください。')
				xTxt.value=0;
				return false;
			}
			
		} else {
		
			for(xloop = 0; xloop < xloopNumber; xloop++){
				
				//空白の削除
				xTxt = document.frmUpdateReload.txtHyouzijun[xloop]
				for (xNumber = 0; xNumber < 3; xNumber++) {
					xTxt.value = xTxt.value.replace(" ","")
					xTxt.value = xTxt.value.replace("　","")
				}
				
				//全角を半角に変換
				cfToHankaku(xTxt);
				
				//必須入力
				if(xTxt.value==''){
					alert('表示順は必ず入力してください');
					xTxt.value=0;
					return false;
				}
				
				//英数字以外入力不可
				moto = xTxt.value;
				result = moto.search(/[^0-9 ]/)
				if (result >= 0) {
					alert('表示順は数値で入力してください。')
					xTxt.value=0;
					return false;
				}
			}
		}
	}
	return true;
}

//表示順の入力チェック
function afHyouziNyuryokuChk(txthyouzi){
	
	var xTxt = txthyouzi
	
	//空白の削除
	for (xNumber = 0; xNumber < 3; xNumber++) {
	xTxt.value = xTxt.value.replace(" ","")
	xTxt.value = xTxt.value.replace("　","")
	}
	
	//全角を半角に変換
	cfToHankaku(xTxt);
	
	//必須入力
	if(xTxt.value==''){
		alert('表示順は必ず入力してください');
		txthyouzi.value=0;
		return false;
	}
	
	//英数字以外入力不可
	moto = xTxt.value;
	result = moto.search(/[^0-9 ]/)
	if (result >= 0) {
	alert('表示順は数値で入力してください。')
	txthyouzi.value=0;
	return false;
	}
}

//■全選択押下時前ボタンを押下不可にする■
function ajAllDisabled()
{
	var xTxt
	var xloop
	var xloopNumber
	xTxt = document.frmUpdateReload.KaijoButton
	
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
	document.frmUpdateReload.ZenKaijoButton[0].disabled = true;
	document.frmUpdateReload.ZenKaijoButton[1].disabled = true;
	//■登録ボタンは必ず2つ■
	document.frmUpdateReload.TourokuButton[0].disabled = true;
	document.frmUpdateReload.TourokuButton[1].disabled = true;
	
	parent.fraselect_item.ajAllDisabled();
	
	return true;
}

function ajDisabletxt(int){
	var xTxt
	var xloop
	var xloopNumber
	
	xTxt = document.frmUpdateReload.txtHyouzijun
	
	//■表示順用txtがひとつでも定義されているときだけ■
	if (xTxt != undefined){
		xloopNumber = xTxt.length
		//■txtが一つの時■
		if (xloopNumber == undefined){
			xTxt.disabled = true;
		}else{
			xTxt[int].disabled = true;
		}
	}
	
	return true;
}

// 通常時の登録押下時処理
function afOnClickNormalRegist() {
	var xConfirm
	
	if (document.frmUpdateReload.txtMailAdd != undefined) {
	    if (cfMailCheck(document.frmUpdateReload.txtMailAdd.value)==false){return false};
		if (csFuncToHankaku(document.frmUpdateReload.txtMailAdd)==false){return false};
		if (csFuncChkZenkaku(document.frmUpdateReload.txtMailAdd)==false){return false};
		document.frmTouroku.hidMailAddress.value=document.frmUpdateReload.txtMailAdd.value;
	}
	xConfirm = confirm('登録してもよろしいですか？');
	
	return xConfirm;
}

// メールのチェック
function cfMailCheck(xMailAdd) {
	
	//メール入力チェック
	moto = xMailAdd
	moto = new String(moto)
	len = moto.length
	result = moto.search(/[^0-9a-zA-Z\.~\-_@]/)
	if (len > 0 ) {
	    if (len > 50) {
		    alert('メールアドレスは半角英数50文字で入力してください。')
		    frmUpdateReload.txtMailAdd.focus()
		    return false;
	    }
	    if (result >= 0) {
		    alert('メールアドレスに使用できない文字が含まれています。')
		    frmUpdateReload.txtMailAdd.focus()
		    return false;
	    }
	    result = moto.search(/([0-9a-zA-Z]|\.|~|-|_)+@([0-9a-zA-Z]|~|-|_)+\.([0-9a-zA-Z]|\.|~|-|_)+/)
	    if (result == 0) {
	    } else {
		    alert('メールアドレスが不正です。\n正しいメールアドレスを入力してください。')
		    frmUpdateReload.txtMailAdd.focus()
		    return false;
	    }
	}
	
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
	Dim xSelectFoodCnt      '選択食材数
	Dim xSelectFoodTbl()    '選択アイテムテーブル		
	Dim apstrResult			'結果格納用変数
	
	Dim xShoriTbl			'処理テーブル
	Dim xHyouzijun			'表示順
	
	Dim xbgcolor			'bgColor
	Dim xfontcolor			'fontColor
	
	Dim xTblWidth			'テーブル可変用width
	
	Dim apstrMailAddress		'商品情報変更時メール送信アドレス
	
	Call Main()
	
Sub Main()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'DB接続
	If cfConnectDatabase = False Then
		Call csOutputLogTxt(err.number, "Main(update_item.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf100")
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
	
	Select Case Request("hidPhase")
		Case "1"
			
		Case "2"	'SelectItemの全選択押下時
			'全項目に選択フラグをたてる
			Call asUpdateHyouzijun
			Call asAllSentaku
			
		Case Else	'SearchItemから遷移時
			If Request("hidShoriTblflg") = "2" Then
				'DLパターン設定時、表示順を更新
				Call asUpdateHyouzijun
			End If
			'選択項目に表示フラグをたてる
			If Request("hidPhase")="0" then
				Call afMakeWMSentaku(Request("hidMastercd"),Request("hidRenban"),Request("hidUpdateflg"))
			End If
			
	End Select
	
	'■処理テーブルの変更■
	Select Case Request("hidShoriTblflg")
		Case "2"
			xShoriTbl = " WM_FDB商品情報条件設定_パターン明細 "
			xTblWidth="340px"
		Case Else
			xShoriTbl = " WM_FDB商品情報条件設定_項目設定 "
			xTblWidth="300px"
	End Select
	
	Call asUpdateKoumokuselect
	
	if Request("hidShoriTblflg") ="2" then
	    Call asSyokuzaiDataInv
	else
	    'xSelectItemCnt = 0
	end if
	
	'メール送信先アドレスを取得
	If (Request("hidShoriTblflg") = "0") And (Session("wk_ComType") = "3") And (Request("hidHikoukaiShoriflg") <> "1") Then
		If Trim(CStr(Request("hidUpdateflg"))) = "1" Then
			apstrMailAddress = Trim(CStr(Request("txtMailAdd")))
		Else
			If Not afGetMailAddress Then
				Call asDisplayMsg(99)
				Exit Sub
			End If
		End If
	Else
		apstrMailAddress = ""
	End If
	
	Call cfCloseDatabase
	
%>
<%if Request("hidendflg") = "1" then%>
<%if xSelectItemCnt = 0 then%>
<body onload="alert('項目を選択してください。'),parent.fraselect_item.ajAllabled()" onunload="ajPatWindowChk(),ajKoumokuInfoWindowChk()">
<%else%>
<body onload="parent.fraselect_item.frmSelectReload.submit();asPatWindowOpen('<%=Request("hidCreateData")%>','<%=Request("hidShoriTblflg")%>','<%=Request("hidPatternID")%>','<%=Session("wk_ComType")%>','<%=Request("hidFoodCnt")%>')" onunload="ajPatWindowChk(),ajKoumokuInfoWindowChk()">
<%end if%>
<%elseif Request("hidPhase") ="2" then%>
<body onload="parent.fraselect_item.frmSelectReload.submit();" onunload="ajPatWindowChk(),ajKoumokuInfoWindowChk()">
<%else%>
	<%if Request("hidShokaiflg") = "0" or Request("hidShokaiflg") = "" then%>
		<body onload="if(top.fraCommand){top.fraCommand.asjKensakuBtnDisabled('false');}" onunload="ajPatWindowChk(),ajKoumokuInfoWindowChk()">
	<%else%>
		<body  onunload="ajPatWindowChk(),ajKoumokuInfoWindowChk()">
	<%end if%>
<%end if%>
<form action="update_item.asp" method="POST" name="frmUpdateReload" target="fraupdate_item">
	<table border="0" align="center" width="<%=xTblWidth%>" height="1px">
	<tr>
		<td>&nbsp;</td>
		<td align="right">
		<%if Request("hidShokaiflg")<>"2" then%>
			<%if Request("hidShoriTblflg") <>"2" then%>
				<input type="button" value="登録" name="TourokuButton" onclick="if(afOnClickNormalRegist()==true){ajAllDisabled(),frmTouroku.submit()}" style="width:65px;background-color:tomato;color:white;" />
			<%else%>
				<%if xSelectItemCnt = 0 then%>
					<input type="button" value="登録" name="TourokuButton" onclick="alert('項目を選択してください。')" style="width:65px;background-color:tomato;color:white;"/>
				<%else%>
					<input type="button" value="登録" name="TourokuButton" onclick="if (ajHyouzijunChk()==true){ajAllDisabled(),asSetend(),frmUpdateReload.submit();}" style="width:65px;background-color:tomato;color:white;"/>
				<%end if%>
			<%end if%>
		<%else%>
			<input type="button" value="一時設定" name="TourokuButton" onclick="if(confirm('一時設定を行ってもよろしいですか？')==true){ajAllDisabled(),frmTouroku.submit()}" style="width:65px;background-color:tomato;color:white;"/>
		<%end if%>
		</td>
	</tr>
	<tr>
		<td align="left" style="font-size:25">
		<%if Request("hidShoriTblflg") = "2" then%>
			<strong>||DL項目選択</strong>
		<%elseif Request("hidHikoukaiShoriflg") ="1" then%>
		
			<%If Trim(CStr(Request("hidKoumokuSentaku"))) = "0" Then%>
				<%'非公開項目制御の場合%>
				<strong>||非公開項目設定</strong>
			<%Else%>
				<%'公開項目制御の場合%>
				<strong>||公開項目設定</strong>
			<%End If%>
			
		<%else%>
			<strong>||必須項目選択</strong>
		<%end if%>
		</td>
		<td align="right">
			<input type="button" name="ZenKaijoButton" value="全解除" onclick="ajAllDisabled();ajSetDataChangeflg();ajChangePhaseAllSentaku();parent.fraselect_item.frmSelectReload.submit();<%'frmUpdateReload.submit()%>"/>
		</td>
	</tr>
	</table>
	<table border="1" align="center" width="<%=xTblWidth%>" bordercolor="black" CELLPADDING="0">
	<tr class="tdHead font01">
		<td align="center" width="*">
			項目
		</td>
		<%if Request("hidShoriTblflg") = "2" then%>
		<td align="center" width="40px">
			表示順
		</td>
		<%end if%>
		<td align="center" width="40px">
			選択
		</td>
	</tr>
	<%call afSetWMSentaku()%>
	</table>
	<table border="0" align="center" width="<%=xTblWidth%>">
	<tr>
		<td align="right">
			<input type="button" name="ZenKaijoButton" value="全解除" onclick="ajAllDisabled(),ajSetDataChangeflg();ajChangePhaseAllSentaku();parent.fraselect_item.frmSelectReload.submit();<%'frmUpdateReload.submit()%>"/>
		</td>
	</tr>
	<%If (Request("hidShoriTblflg") = "0") And (Session("wk_ComType") = "3") And (Request("hidHikoukaiShoriflg") <> "1") Then%>
	<tr>
		<td align="right">
			<table border="1" align="center" bordercolor="black" CELLPADDING="0" style="width:<%=xTblWidth%>;">
			<tr>
				<td align="left" class="tdHead font01" style="text-align:center;">
					商品情報変更時送信メールアドレス
				</td>
			</tr>
			<tr>
				<td align="left">
					<input type="text" name="txtMailAdd" style="width:100%;" maxlength="50" value="<%= apstrMailAddress%>"/>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<%End If%>
	<tr>
		<td align="right">
		<%if Request("hidShokaiflg")<>"2" then%>
			<%if Request("hidShoriTblflg") <>"2" then%>
				<input type="button" value="登録" name="TourokuButton" onclick="if(afOnClickNormalRegist()==true){ajAllDisabled();frmTouroku.submit()}" style="width:65px;background-color:tomato;color:white;"/>
			<%else%>
				<%if xSelectItemCnt = 0 then%>
					<input type="button" value="登録" name="TourokuButton" onclick="alert('項目を選択してください。')" style="width:65px;background-color:tomato;color:white;"/>
				<%else%>
					<input type="button" value="登録" name="TourokuButton" onclick="if (ajHyouzijunChk()==true){ajAllDisabled(),asSetend(),frmUpdateReload.submit();}" style="width:65px;background-color:tomato;color:white;"/>
				<%end if%>
			<%end if%>
		<%else%>
			<input type="button" value="一時設定" name="TourokuButton" onclick="if(confirm('一時設定を行ってもよろしいですか？')==true){ajAllDisabled();frmTouroku.submit()}" style="width:65px;background-color:tomato;color:white;"/>
		<%end if%>
		</td>
	</tr>
	</table>
	<%'■Phase情報■%>
	<input type="hidden" name="hidMastercd"			value="0"/>
	<input type="hidden" name="hidRenban"			value="0"/>
	<Input type="hidden" name="hidUpdateflg"		value="1"/>
	<%'■SearchItem押下ボタン情報■%>
	<input type="hidden" name="hidItem"				value="<%=Request("hidItem")%>"			/>
	<input type="hidden" name="hidITF"				value="<%=Request("hidITF")%>"			/>
	<input type="hidden" name="hidNaiyaku"			value="<%=Request("hidNaiyaku")%>"		/>
	<input type="hidden" name="hidImgfile"			value="<%=Request("hidImgfile")%>"		/>
	<input type="hidden" name="hidImgfile"			value="<%=Request("hidFoodMst")%>"		/>
	<%'■絞込みチェックボックス■%>
	<%if Request("hidSentaku") = "0" then%>

	<%else%>
	<input type="hidden" name="hidSentaku"			value="<%=Request("hidSentaku")%>"/>
	<%end if%>
	<%'■その他必要保持情報■%>
	<input type="hidden" name="hidCreateData"		value="<%=Request("hidCreateData")%>"/>
	<input type="hidden" name="hidShoriTblflg"		value="<%=Request("hidShoriTblflg")%>"/>
	<input type="hidden" name="hidHikoukaiShoriflg" value="<%=Request("hidHikoukaiShoriflg")%>"/>
	<input type="hidden" name="hidShokaiflg"		value="<%=Request("hidShokaiflg")%>"/>
	<input type="hidden" name="hidPatternID"		value="<%=Request("hidPatternID")%>"/>
	<input type="hidden" name="hidTishoTenpo"		value="<%=Request("hidTishoTenpo")%>"/>
	<input type="hidden" name="hidKoumokuSentaku"	value="<%=Request("hidKoumokuSentaku")%>"/>	<%'非公開/公開ﾎﾞﾀﾝ%>
	<input type="hidden" name="hidTaishoShohin"		value="<%=Request("hidTaishoShohin")%>"/>	<%'PB/NB分類ｺｰﾄﾞ%>
	
	<%'■照会画面一時設定用■%>
	<input type="hidden" name="hidTorihikiCD" value="<%=Request("hidTorihikiCD")%>"/>
	<input type="hidden" name="hidTorihikikbn" value="<%=Request("hidTorihikikbn")%>"/>
	<input type="hidden" name="hidPhase" value="0"/>
	
	<%'■検索条件情報■%>
	<input type="hidden" name="hidKensakuJouken" value="<%=Request("hidKensakuJouken")%>"/>
	
	<%'■処理終了■%>
	<input type="hidden" name="hidendflg"/>
	<%'■表示順用■%>
	<input type="hidden" name="hidHyozijunMasterAndRenban"	value="<%=Request("hidHyozijunMasterAndRenban")%>"/>
	<%'■食材件数■%>
	<input type="hidden" name="hidFoodCnt" value="<%=xSelectFoodCnt%>"/>
</form>
<form target="fraMeisai" action="meisai.asp" name="frmTouroku">
	<%'■必須項目■%>
	<%if Request("hidHikoukaiShoriflg") <>"1" then%>
	<input type="hidden" name="InsertComplete"	value="0"/>
	<%else%>
	<input type="hidden" name="InsertComplete"	value="1"/>
	<%end if%>
	<input type="hidden" name="hidShokaiflg"	value="<%=Request("hidShokaiflg")%>"/>
	<%if Request("hidTishoTenpo")<>"" then%>
		<input type="hidden" name="hidTishoTenpo"	value="<%=Request("hidTishoTenpo")%>"/>
	<%else%>
		<input type="hidden" name="hidTishoTenpo"	value="0"/>
	<%end if%>
	<input type="hidden" name="hidCreateData"	value="<%=Request("hidCreateData")%>"	/>
	<input type="hidden" name="txtHyouzijun"	value="<%=Request("txtHyouzijun")%>"	/>
	
	<input type="hidden" name="hidKoumokuSentaku"	value="<%=Request("hidKoumokuSentaku")%>"/>
	<input type="hidden" name="hidTaishoShohin"		value="<%=Request("hidTaishoShohin")%>"/>
	
	<%'■照会画面一時設定用■%>
	<input type="hidden" name="hidTorihikiCD" value="<%=Request("hidTorihikiCD")%>"		/>
	<input type="hidden" name="hidTorihikikbn" value="<%=Request("hidTorihikikbn")%>"	/>
	<input type="hidden" name="hidMailAddress" value="<%= apstrMailAddress%>"/>
	
	<%'■検索条件情報■%>
	<input type="hidden" name="hidKensakuJouken" value="<%=Request("hidKensakuJouken")%>"/>
	
</form>
</body>
</html>
<%
end sub
%>

<%
Sub asAllKaijo()
'************************************************************************
'*  関数名　　: asAllKaijo() 
'*  版数　　　: 001
'*  機能概要　: 表示されているカテゴリー全てに表示フラグをたてる
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
	
	'処理するテーブルを選択 
	select case Request("hidShoriTblflg")
	case "2"
		xShoriTbl = " WM_FDB商品情報条件設定_パターン明細 "
	case else
		xShoriTbl = " WM_FDB商品情報条件設定_項目設定 "
	end select

	'☆★Update文作成★☆
	xSql =			" Update	" & xShoriTbl
	xSql = xSql	&	" Set	選択フラグ = 0 "
	if Request("hidShoriTblflg") = "2" then
		xSql = xSql	&	",DL表示順 = 0 "
	end if
	xSql = xSql &	" Where		SESSIONID		='"	&	Session.SessionID & "'"
	xSql = xSql	&	" and		作成日時		='"	&	Request("hidCreateData") & "'"
	if xSql <>"" then
		objConn.execute xSQL
	end if
	
End Sub
%>

<%
sub asUpdateKoumokuselect()
'************************************************************************
'*  関数名　　: asUpdateKoumokuselect() 
'*  版数　　　: 001
'*  機能概要　: 選択フラグがたっている項目をセレクト
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*			  : 2010/07/12 Rev 10.7.12 SELECT文中ORDER BY の変更　by 神田
'*		      : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'************************************************************************
	'項目設定をSelect
	xSql =			" SELECT	"
	xSql = xSql	&	" 項目名 "
	xSql = xSql	&	",項目連番"
	xSql = xSql	&	",マスタ識別CD"
	xSql = xSql	&	",選択フラグ"
	xSql = xSql	&	",常時表示フラグ"
	xSql = xSql	&	",注釈ポップアップフラグ"
	xSql = xSql	&	",表示順"
	if Request("hidShoriTblflg") ="2" then
	xSql = xSql	&	" ,DL表示順 "
	end if
	xSql = xSql	&	" FROM		" & xShoriTbl
	xSql = xSql	&	" WHERE		( "
	xSql = xSql	&	" 選択フラグ		=	1	"
	
	if Request("hidShoriTblflg") <>"2" then
		xSql = xSql	&	" OR		常時表示フラグ	=	1  "
	end if
	xSql = xSql	&	" ) "
	xSql = xSql	&	" AND		SESSIONID		='"	&	Session.SessionID & "'"
	xSql = xSql	&	" AND		作成日時		='"	&	Request("hidCreateData") & "'"
	if Request("hidShoriTblflg") = "0" then
	xSql = xSql	&	" AND		照会フラグ		= 0 "
	end if
	xSql = xSql	&	" ORDER BY "
	if Request("hidShoriTblflg") ="2" then
		xSql = xSql	&	" 選択フラグ DESC,DL表示順 ASC "
	else
		xSql = xSql	&	" 常時表示フラグ DESC "
	end if
	xSql = xSql	&	" , マスタ識別CD ASC,表示順 ,項目連番 ASC "

	apstrResult = cfMkArraySearchData(xSQL,xSelectItemCnt,xSelectItemTbl,false)
End Sub
%>

<%
sub asSyokuzaiDataInv()
'************************************************************************
'*  関数名　　: asSyokuzaiDataInv() 
'*  版数　　　: 001
'*  機能概要　: 食材情報有無
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'***********************************************************************
	
	xSql =			" SELECT	"
	xSql = xSql	&	" マスタ識別CD"
	xSql = xSql	&	",常時表示フラグ"
	xSql = xSql	&	" FROM  WM_FDB商品情報条件設定_パターン明細 "
	xSql = xSql	&	" WHERE  "
	xSql = xSql	&	" マスタ識別CD         = 9 "	
	xSql = xSql	&	" AND  選択フラグ      = 1 "	
	xSql = xSql	&	" AND  常時表示フラグ  = 0 "
	xSql = xSql	&	" AND  SESSIONID       = '" & Session.SessionID & "'"
	xSql = xSql	&	" AND  作成日時        = '" & Request("hidCreateData") & "'"
	apstrResult = cfMkArraySearchData(xSql,xSelectFoodCnt,xSelectFoodTbl,false)
End Sub
%>

<%
Sub asAllSentaku()
'************************************************************************
'*  関数名　　: asAllSentaku() 
'*  版数　　　: 001
'*  機能概要　: 表示されているカテゴリー全てに表示フラグをたてる
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*		      : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'************************************************************************
	Dim xHyouziItemCnt		'◆表示カテゴリー数◆
	Dim xHyouziItemTbl()	'◆表示カテゴリーテーブル◆
	
	Dim xNumber

	'処理するテーブルを選択
	select case Request("hidShoriTblflg")
	case "2"
		xShoriTbl = " WM_FDB商品情報条件設定_パターン明細 "
		xSql =			" Select max(DL表示順) "
		xSql = xSql	&	" from " & xShoriTbl
		xSql = xSql	&	" where	SESSIONID		='"	&	Session.SessionID & "'"
		xSql = xSql	&	" and	作成日時		='"	&	Request("hidCreateData") & "'"
		apstrResult = cfMkArraySearchData(xSQL,xSelectItemCnt,xSelectItemTbl,false)
		xHyouzijun = cint(xSelectItemTbl(0,0))
	case else
		xShoriTbl = " WM_FDB商品情報条件設定_項目設定 "
	end select
	xSql =			" Select	項目連番,マスタ識別CD,表示順"
	if Request("hidShoriTblflg") ="2" then
		xSql = xSql	&	",Row_Number() over (order by 常時表示フラグ desc ,商品情報ﾌﾗｸﾞ,マスタ識別CD,表示順,項目連番) "
		xSql = xSql	&	",商品情報ﾌﾗｸﾞ "
	end if
	xSql = xSql	&	" from		" & xShoriTbl
		if Request("hidShoriTblflg") ="2" then
			xSql = xSql	&	" Where		((表示フラグ		=	1	) or (常時表示フラグ = 1 and マスタ識別CD = 0) or (常時表示フラグ = 1 and マスタ識別CD = 9))"
		else
			xSql = xSql	&	" Where		表示フラグ		=	1	"
		end if
	xSql = xSql	&	" and		選択フラグ		= 0 "
	xSql = xSql	&	" and		SESSIONID		= '"	&	Session.SessionID & "'"
	xSql = xSql	&	" and		作成日時		= '"	&	Request("hidCreateData") & "'"
	if Request("hidShoriTblflg") ="0" then
		xSql = xSql	&	" and		照会フラグ		= 0 "
	end if
	if Request("hidShoriTblflg") ="2" then
	    xSql = xSql	&	" order by 常時表示フラグ desc ,商品情報ﾌﾗｸﾞ ,マスタ識別CD,表示順,項目連番 "
	end if
		
	apstrResult = cfMkArraySearchData(xSQL,xHyouziItemCnt,xHyouziItemTbl,false)
	'■変数初期化■
	xSql=""
	'☆★Update文を複数作成★☆
	for xIdx = 0 to xHyouziItemCnt-1
		xSql = xSql	&	" Update	" & xShoriTbl
		xSql = xSql	&	" Set	選択フラグ = 1 "
		if Request("hidShoriTblflg") ="2" then
			xNumber = xHyouzijun + cint(xHyouziItemTbl(3,xidx))
			'最大値を超える場合は戻す。(999として登録)
			if xNumber > 999 then
				xNumber = 999
			end if
			xSql = xSql	&	" ,DL表示順 = " & xNumber
		end if
		xSql = xSql &	" Where		SESSIONID		='"	&	Session.SessionID & "'"
		xSql = xSql	&	" and		作成日時		='"	&	Request("hidCreateData") & "'"
		xSql = xSql	&	" and		マスタ識別CD	="	&	xHyouziItemTbl(1,xidx)
		xSql = xSql	&	" and		項目連番		="	&	xHyouziItemTbl(0,xidx)
	next

	'■表示項目無し時はSQL文無しの為■	
	if xSql <>"" then
		objConn.execute xSQL
	end if
	
End Sub
%>

<%
Function afGetMailAddress()
'************************************************************************
'*  関数名　　: afGetMailAddress() 
'*  版数　　　: 001
'*  機能概要　: 商品情報変更時メール送信アドレスを取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False失敗
'*  備考　　　:
'*  更新履歴  : 2010/02/15 Rev 9.11.4 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	
	afGetMailAddress = False

	xSql = ""
	xSql = xSql & "SELECT ﾒｰﾙｱﾄﾞﾚｽ"
	xSql = xSql & "  FROM M_FDB商品情報変更ﾒｰﾙ送信管理"
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCd")
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "afGetMailAddress(update_item.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
			Exit Function
		Case SQL_DATA_NONE
			'データ無しの場合
			apstrMailAddress = ""
			afGetMailAddress = True
			Exit Function
	End Select
	
	apstrMailAddress = xarrTempTbl(0,0)
	
	afGetMailAddress = True
End Function
%>