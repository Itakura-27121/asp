<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="update_iphone.asp"-->
<!--#INCLUDE FILE="update_ipad.asp"-->
<%
'************************************************************************
'*  ファイル名	: update.asp
'*  版数		: 002
'*  機能概要	: 登録画面を表示
'*  備考		:
'*  更新履歴	: 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'*				: 2011/03/25 Ver 11.3.25 iPhone/iPad対応 by 鈴木
'*				: Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'*				: Rev 13.9.6  半角カンマ削除対応 by 土井
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then	'タブレットログオンの場合%>
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<%End If%>
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then	'スマートフォンログオンの場合%>
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<%End If%>
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//登録前チェック(更新ボタン押下時)
function afAddDateChk()
{
	var idx;
	var xMongon;
	var xTekiyoK;
	
	for (idx=0; idx < document.frmUpdate.hidGyoCount.value; idx++){
		//摘要区分が"文言のみ"or"CD+文言"
		xTekiyoK = "hidTekiyoK" + idx
		if((document['frmUpdate'][xTekiyoK].value==2) || (document['frmUpdate'][xTekiyoK].value==3)){
			//文字数チェック(txtMongon)
			xMongon = 'txtMongon'+idx
	        //Rev 13.9.6 半角カンマ削除
	        while(xMongon.search("[,]")!=-1){
		        xMongon=xMongon.replace(",", "");
	        }
	        <% csChkSQL "document.frmUpdate.elements[xMongon]" %>
			<% csChkLength "document.frmUpdate.elements[xMongon]",60 %>	
		}
	}
	
	return true;
}

//Rev 13.9.6 add 登録前半角カンマチェック(更新ボタン押下時)
function afAddDateChk2()
{
	var idx;
	var xMongon;
	var xTekiyoK;
	
	for (idx=0; idx < document.frmUpdate.hidGyoCount.value; idx++){
		//摘要区分が"文言のみ"or"CD+文言"
		xTekiyoK = "hidTekiyoK" + idx
		if((document['frmUpdate'][xTekiyoK].value==2) || (document['frmUpdate'][xTekiyoK].value==3)){
			xMongon = 'txtMongon'+idx
	        	while(document.frmUpdate.elements[xMongon].value.search("[,]")!=-1){
		        	alert("半角カンマは入力できません");
				document.frmUpdate.elements[xMongon].focus();
				return false;
	        }
		}
	}	
	return true;
}

//検索条件データ設定
function afSetDate(xFrm)
{
	document[xFrm].hidTourokuFlg.value = "1" //登録フラグ
	document[xFrm].hidTable.value = "<%=Request("hidTable")%>" //ワークテーブル名
	document[xFrm].hidSyokuzaiCd.value = "<%=Request("hidSyokuzaiCd")%>" //食材CD
	document[xFrm].hidSakuseiDate.value = "<%=Request("hidSakuseiDate")%>" //作成日時
}

//摘要名称変更時処理
function afTekiyoChg(xIndex,xSelect)
{
	var xTekiyoCD  //摘要CD
	var xTekiyoNM  //摘要名称
	var xTekiyoM   //摘要文言
	var xTekiyoK   //摘要区分
	
	xTekiyoK = "hidTekiyoK" + xIndex
	xTekiyoCD = "hidTekiyoCD" + xIndex
	xTekiyoNM = "hidTekiyoNM" + xIndex
	xTekiyoM = "txtMongon" + xIndex
	//選択した摘要CDをhiddenに設定
	if(xSelect==0){
		document['frmUpdate'][xTekiyoCD].value = 0
		document['frmUpdate'][xTekiyoNM].value = ""
	}else{
		document['frmUpdate'][xTekiyoCD].value = wkTekiyoNM[xIndex][1][xSelect-1]
		document['frmUpdate'][xTekiyoNM].value = wkTekiyoNM[xIndex][2][xSelect-1]
	}
	//摘要区分が"文言のみ"or"CD+文言"
	//かつ摘要文言に設定がなければ、摘要CDに該当する摘要文言をデフォルト設定
	if((document['frmUpdate'][xTekiyoK].value==2) || (document['frmUpdate'][xTekiyoK].value==3)){
		if((wkShokuzaiTbl[0][xIndex] == "") || (document['frmUpdate'][xTekiyoM].value == "")){
			document['frmUpdate'][xTekiyoM].value = wkTekiyoNM[xIndex][3][xSelect-1];
		}
	}
	//摘要名称が"選択なし"の場合、文言はdisabled
	if(document['frmUpdate'][xTekiyoK].value==3){
		document['frmUpdate'][xTekiyoM].disabled = false;
		if(document['frmUpdate'][xTekiyoCD].value==0){
			document['frmUpdate'][xTekiyoM].disabled = true;
			document['frmUpdate'][xTekiyoM].value = "";
		}
	}
}

//検索方向、ﾌｪｰｽﾞのセット
function asChgKensakuhoukou(apintKey)
{
	document.frmUpdate.hidKensakuHoukou.value=apintKey
	document.frmUpdate.hidPhase.value=1
	document.frmUpdate.hidTourokuFlg.value=1
}

//-->
</script>
<title>摘要文言設定</title>
</head>

<%
	Dim agstrShokuzaiTbl()		'企業食材情報取得結果格納配列
	Dim aglntShokuzaiCnt		'企業食材情報取得結果件数
	Dim agintShokuzaiResult		'企業食材情報検索結果
	Dim agstrTekiyoNMM()		'摘要名称マスタ情報取得結果格納配列
	Dim aglntTekiyoNMCnt		'摘要名称マスタ情報取得結果件数
	Dim agintTekiyoNMResult		'摘要名称マスタ情報検索結果
	Dim xIdx                    'カウンタ
	Dim xIdx2                   'カウンタ２
	Dim agintTyoufukuFlg        '重複しているか(0:重複 1:重複なし)
	Dim agstrTourokuFlg         '登録か否か(1:ワーク登録 2:テーブル登録)
	Dim agintPhase				'フェーズ（1:発注文言設定画面より遷移）
	
	Dim agintKensakuHoukou	    '検索方向
	Dim agintHyoujiKensu        '表示件数
	Dim agintRcdNum		        'ﾚｺｰﾄﾞ番号
	
	Dim agstrWkID               'セッションID
	Dim aglngKigyoCd	   		'引継企業コード	
	Dim agstrSakuseiDate		'作成日時
	Dim agstrSyokuzaiCd		    '企業食材CD
	Dim agstrTable		        '更新対象テーブル
	Dim agstrBaseday	        '基点日（週間発注遷移時のみ）
	Dim agstrDispFlg            '表示フラグ（週間発注遷移時のみ）
	
	Dim aglngTenpoCd	        '検索条件設定:店舗CD
	Dim aglngBumonCd	        '検索条件設定:部門CD
	Dim aglngHBunruiCd	        '検索条件設定:発注分類CD
	Dim aglngKamokuCd	        '検索条件設定:科目CD
	Dim aglngNouhinbi	        '検索条件設定:納品日
	Dim aglngShokuzaiCdF        '検索条件設定:企業食材CD_from
	Dim aglngShokuzaiCdT 	    '検索条件設定:企業食材CD_from
	Dim aglngShokuzaiNM	        '検索条件設定:企業食材名称
	Dim aglngTekiyou	        '検索条件設定:摘要設定
	
	'メイン
	Call Main
	'DB接続解除
	Call cfCloseDatabase

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'セッションID
	agstrWkID = SESSION.SessionID
	'フェーズ
	agintPhase = CInt(Request("hidPhase"))
	'登録フラグ
	agstrTourokuFlg = Request("hidTourokuFlg")
	'引継企業コード
	aglngKigyoCd = Session("wk_ComCD")
	'作成日時
	If CStr(agintPhase) = "1" and CStr(agstrTourokuFlg) <> "1" and CStr(agstrTourokuFlg) <> "2" Then
		agstrSakuseiDate = cfSetDatetime()
	Else
		agstrSakuseiDate = Request("hidSakuseiDate")
	End If
	'企業食材CD
	agstrSyokuzaiCd = Request("hidSyokuzaiCd")
	'更新対象ワークテーブル
	agstrTable = Request("hidTable")
	'基点日（週間発注遷移時のみ）
	agstrBaseday = Request("hidBaseday")
	'表示フラグ（週間発注遷移時のみ）
	agstrDispFlg = Request("hidDispFlg")
	
	'↓検索条件設定↓
		'表示件数
		If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
			'ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ
			agintHyoujiKensu = 999
		Else
			'PC
			agintHyoujiKensu = Request("selKensu")
		End If
		'店舗CD
		aglngTenpoCd = Request("selTenpo")
		'部門CD
		aglngBumonCd = Replace(Request("selBumon"),"NOSELECT","0")
		'発注分類CD
		aglngHBunruiCd = Replace(Request("selBunrui"),"NOSELECT","0")
		'科目CD
		aglngKamokuCd = Replace(Request("selKamoku"),"NOSELECT","0")
		'納品日
		If Request("selNouhinbi_Year") <> 0 Then
			aglngNouhinbi = Request("selNouhinbi_Year") & "/" & _
							Request("selNouhinbi_Month") & "/" & Request("selNouhinbi_Day")
		Else
			aglngNouhinbi = ""
		End If						
		'企業食材CD_from
		aglngShokuzaiCdF = Request("txtCodeFrom")
		'企業食材CD_to
		aglngShokuzaiCdT = Request("txtCodeTo")
		'企業食材名称
		aglngShokuzaiNM = Request("txtName")
		'摘要設定
		aglngTekiyou = Request("rdoTekiyoKbn")
	'↑検索条件設定↑
	
	'ﾚｺｰﾄﾞ番号
	agintRcdNum = Request("hidRcdNumber")
	'検索方向
	if Request("hidKensakuHoukou")="" then
		'初期画面
		agintKensakuHoukou = 0	
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(900)
		Exit Sub
	End If
	
	'摘要名称取得失敗時
	If CStr(Request("errFlg")) = "1" Then
		Call asDisplayMsg(1000)
		Exit Sub
	End If

	'◆◆◆登録処理◆◆◆
	If CStr(agstrTourokuFlg) = "1" Or CStr(agstrTourokuFlg) = "2" Then
		If Not(afUpdate()) Then
			Call asDisplayMsg(100)
			Exit Sub
		End If
		If CStr(agintPhase) <> "1" Then
			Call asDisplayMsg(200)
			Exit Sub
		End If
	End If
		
	'◆◆◆食材データ取得◆◆◆
	If CStr(agintPhase) = "1" Then
		'ﾒﾆｭｰより遷移時
		If CStr(agstrTourokuFlg) = "2" Then
			'更新時
			If Not(afUpdateHattyuu()) Then Exit Sub
			Call asDisplayMsg(200)
			Exit Sub
		Else
			'検索/次へ/前へ
			If Not(afgetShokuzaiData()) Then Exit Sub
		End If
	Else
		'発注画面より遷移時
		If Not(afgetShokuzaiData2()) Then Exit Sub
	End If

	'◆◆◆摘要名称データ取得◆◆◆
	'全食材データが同じ仕入先なら、afgetTekiyoNMの呼び出しは１回
	agintTyoufukuFlg = 0
	For xIdx = 0 To ubound(agstrShokuzaiTbl,2)
		For xIdx2 = xIdx To ubound(agstrShokuzaiTbl,2)
			If CStr(agstrShokuzaiTbl(8,xIdx)) <> CStr(agstrShokuzaiTbl(8,xIdx2)) Then
				agintTyoufukuFlg = 1
			End If
		Next
	Next
%>
		<script Language="JavaScript">
		<!--
			wkTekiyoNM = new Array;
		//-->
		</script>
<%	
	'明細表示
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call asEditHTML_iPad()
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call asEditHTML_iPhone()
		Exit Sub
	End If
	'PC
	Call asEditHTML()	

End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim apstrBackHtml	'HTML作成用
Dim apstrNextHtml	'HTML作成用
Dim xIdx

If CStr(agintPhase) = "1" Then 
	'HTML作成
	'ページ判定処理
	select case agintShokuzaiResult
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		apstrBackHtml=""
		apstrNextHtml=""
	case BUTTON_BACK
	'最後のページのときの処理
		apstrBackHtml=" <input type='button' value='前のデータ' id='button1' name='btnBack' " & _
		              " onclick='if(afAddDateChk()){asChgKensakuhoukou(2);parent.fraCommand.afKensakuDisOn();parent.fraCommand.afKoushinDisOn();frmUpdate.submit();}'>"
		apstrNextHtml=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apstrBackHtml=" <input type='button' value='前のデータ' id='button1' name='btnBack' " & _
		              " onclick='if(afAddDateChk()){asChgKensakuhoukou(2);parent.fraCommand.afKensakuDisOn();parent.fraCommand.afKoushinDisOn();frmUpdate.submit();}'>"
		apstrNextHtml=" <input type='button' value='次のデータ' id='button2' name='btnNext' " & _
		              " onclick='if(afAddDateChk()){asChgKensakuhoukou(1);parent.fraCommand.afKensakuDisOn();parent.fraCommand.afKoushinDisOn();frmUpdate.submit();}'>"
	case BUTTON_NEXT
		apstrBackHtml=""
		apstrNextHtml=" <input type='button' value='次のデータ' id='button2' name='btnNext' " & _
		              " onclick='if(afAddDateChk()){asChgKensakuhoukou(1);parent.fraCommand.afKensakuDisOn();parent.fraCommand.afKoushinDisOn();frmUpdate.submit();}'>"
	end select
%>
	<body onload="parent.fraCommand.afKensakuDisOff();parent.fraCommand.afKoushinDisOff();">
	<center>
	<table WIDTH="1000px" height="30px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="25px">
		<td WIDTH="35%" align="right" valign="center">
			<%=apstrBackHtml%>&nbsp;</td>
		<td WIDTH="30%" align="center">
			<table WIDTH="100%" ALIGN="center" height="100%" BORDER="1" CELLSPACING="1" CELLPADDING="0">
			<tr><td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglntShokuzaiCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
				<%for xIdx=1 to (clng(aglntShokuzaiCnt)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu)
					if xIdx = clng(agintRcdNum)/clng(agintHyoujiKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<font color="white"> / <% = (clng(aglntShokuzaiCnt)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu) %>ページ）
				</font></td></tr>
			</table>
		</td>
		<td width="15%" align="left" height="25px" valign="center">&nbsp;<%=apstrNextHtml%></td>
		<td width="*" align="left" height="25px" valign="center">
	<table>
	<tr>
		<td width="15px" bgcolor = "<%=ORDER_TABLE_FIELD%>"></td><td width="80px">通常発注分 </td>
		<td width="15px" bgcolor = "<%=PURCHASE_TABLE_SYUKKA%>"></td><td width="80px">週間発注分 </td>
	</tr>
	</table>
	</td>
	</tr>
	</table>
	</center>
<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	frmUpdate.hidPhase.value="1";
	frmUpdate.hidTourokuFlg.value="1";
	frmUpdate.hidKensakuHoukou.value=1;
	frmUpdate.hidRcdNumber.value=<% = agintHyoujiKensu%> * (xNum - 2);
	frmUpdate.submit();
}
//-->
</script>
<% Else %>
	<body>
	<table height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bgcolor="<% = ORDER_TABLE_FIELD %>" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="80px" height="26px" bgcolor="<% = ORDER_TABLE_TITLE %>" ALIGN="left"><font color="white">食材名</font></td>
			<td nowrap ALIGN="left"><% = cfSetSpace(agstrShokuzaiTbl(13,0)) %></td>
		</tr>
	</table>
	<p>
<% End If %>
	<%
	'検索結果データ表示
	call asKekkaTblHTML
	%>

</body>
</html>

<%
end sub
%>

<%
Sub asKekkaTblHTML()
'************************************************************************
'*  関数名　　: Sub asKekkaTblHTML() 
'*  版数　　　: 001
'*  機能概要　: 登録/更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim xButtonDis
Dim xMongonData
Dim xMeishoFlg  '摘要名称フラグ(0:全食材データが名称表示なし 1:名称表示有)
Dim xMongonFlg  '摘要文言フラグ(0:全食材データが文言表示なし 1:名称表示有)
Dim xBgcolor    '項目背景色：発注予定/発注では色が違う
Dim xGetFlg     '摘要名称1回目取得ﾌﾗｸﾞ(0:未取得 1:取得済)
Dim xMongonDis  '摘要文言のdisabled制御変数

xMeishoFlg = 0
xMongonFlg = 0
For xIdx=0 to ubound(agstrShokuzaiTbl,2)
	If CStr(agstrShokuzaiTbl(0,xIdx)) = "1" Or CStr(agstrShokuzaiTbl(0,xIdx)) = "3" Then
		xMeishoFlg = 1
	End If
	If CStr(agstrShokuzaiTbl(0,xIdx)) = "2" Or CStr(agstrShokuzaiTbl(0,xIdx)) = "3" Then
		xMongonFlg = 1
	End If
Next
If xMeishoFlg = 0 And xMongonFlg = 0 Then
	xButtonDis = "Disabled"
Else
	xButtonDis = ""
End If
%>
	<center>
	<table height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		bgcolor="<% = ORDER_TABLE_FIELD %>" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<form action="update.asp" method="post" name="frmUpdate" target="_self" onsubmit="return false">
		<tr>
			<% If CStr(agintPhase) = "1" Then %>
				<td nowrap width="200px" height="26px" bgcolor="<% = ORDER_TABLE_TITLE %>" ALIGN="center"><font color="white">食材名称</font></td>
			<% End If %>
			<td nowrap width="140px" height="26px" bgcolor="<% = ORDER_TABLE_TITLE %>" ALIGN="center"><font color="white">規格</font></td>
			<td nowrap width="60px" height="26px" bgcolor="<% = ORDER_TABLE_TITLE %>" ALIGN="center"><font color="white">納品日</font></td>
			<% If CStr(agintPhase) = "1" Then %>
				<td nowrap width="40px" height="26px" bgcolor="<% = ORDER_TABLE_TITLE %>" ALIGN="center"><font color="white">数量</font></td>
			<% End If %>
			<%If xMeishoFlg = 1 Then%>
				<td nowrap width="200px" height="26px" bgcolor="<% = ORDER_TABLE_TITLE %>" ALIGN="center"><font color="white">摘要名称</font></td>
			<% End If %>
			<%If xMongonFlg = 1 Then%>
				<td nowrap width="350px" height="26px" bgcolor="<% = ORDER_TABLE_TITLE %>" ALIGN="center"><font color="white">摘要文言</font></td>
			<% End If %>
			<% If CStr(agintPhase) = "1" Then %>
				<td nowrap width="170px" height="26px" bgcolor="<% = ORDER_TABLE_TITLE %>" ALIGN="center"><font color="white">仕入先名</font></td>
			<% End If %>
		</tr>
		<%
		xGetFlg = 0
		For xIdx=0 to ubound(agstrShokuzaiTbl,2)
			If CStr(agintPhase) = "1" Then
				If CStr(agstrShokuzaiTbl(19,xIdx)) = "H_発注予定F" Then
					xBgcolor = PURCHASE_TABLE_SYUKKA
				Else
					xBgcolor = ""
				End If
			Else
				xBgcolor = ""
			End If
			
			If agstrShokuzaiTbl(11,xIdx) <> "none" Then
		%>
				<tr>
					<% If CStr(agintPhase) = "1" Then %>
						<td nowrap bgcolor="<% = xBgcolor %>" align="left">
							<% = cfSetSpace(agstrShokuzaiTbl(13,xIdx)) %>
						</td>
						<INPUT type="hidden" name="hidShokuzaiCd<%=xIdx%>" value="<%=agstrShokuzaiTbl(12,xIdx)%>">
					<% End If %>
					<td nowrap bgcolor="<% = xBgcolor %>" align="left">
						<% = cfSetSpace(agstrShokuzaiTbl(14,xIdx)) %>
					</td>
					<td nowrap bgcolor="<% = xBgcolor %>" align="center">
						<% = Format(cfSetSpace(agstrShokuzaiTbl(11,xIdx)),"mm/dd") %>
					</td>
					<INPUT type="hidden" name="hidNouhinbi<%=xIdx%>" value="<%=agstrShokuzaiTbl(11,xIdx)%>">
					<% If CStr(agintPhase) = "1" Then %>
						<td nowrap bgcolor="<% = xBgcolor %>" align="right">
							<% = cfSetSpace(agstrShokuzaiTbl(15,xIdx)) %>
						</td>
					<% End If %>
					<%
					If CStr(agstrShokuzaiTbl(0,xIdx)) <> "1" And CStr(agstrShokuzaiTbl(0,xIdx)) <> "3" Then
						aglntTekiyoNMCnt=0
					End If
					%>
					<%If xMeishoFlg = 1 Then%>
						<!-- 摘要名称 -->
						<td nowrap bgcolor="<% = xBgcolor %>">
							<%If CStr(agstrShokuzaiTbl(0,xIdx)) = "1" Or CStr(agstrShokuzaiTbl(0,xIdx)) = "3" Then%>
								<select size="1" id="txtTekiyoNM<%=xIdx%>" name="selGyouList" style="WIDTH:200px"
										onchange="afTekiyoChg(<%=xIdx%>,this.selectedIndex);">
								<%
								Call afgetTekiyoNM(agstrShokuzaiTbl(8,xIdx),xIdx,xGetFlg)
								If agintTyoufukuFlg = 0 Then
									xGetFlg = 1
								End If
								'セレクトボックス作成
								Call csMakeList(agstrTekiyoNMM,1,2,agstrShokuzaiTbl(1,xIdx),True,aglntTekiyoNMCnt)
 								%>
								</select>
							<% Else %>
								<INPUT type="hidden" name="txtTekiyoNM<%=xIdx%>" value="">
							<% End If %>
						</td>
					<%End If%>
					<INPUT type="hidden" name="hidTekiyoCD<%=xIdx%>" value=<%=agstrShokuzaiTbl(1,xIdx)%>>
					<%
					If CStr(agstrShokuzaiTbl(0,xIdx)) = "2" Or CStr(agstrShokuzaiTbl(0,xIdx)) = "3" Then
						xMongonData = agstrShokuzaiTbl(3,xIdx)
					Else
						xMongonData = ""
					End If
					'摘要区分"CD+文言"で摘要CDの選択がない場合、文言はDISABLED
					xMongonDis = ""
					If CStr(agstrShokuzaiTbl(0,xIdx)) = "3" And CStr(agstrShokuzaiTbl(1,xIdx)) = "0" Then
						xMongonDis = "disabled"
					End If
					%>
					<%If xMongonFlg = 1 Then%>
						<!-- 摘要文言 -->
						<td nowrap bgcolor="<% = xBgcolor %>" align="left">
							<%If CStr(agstrShokuzaiTbl(0,xIdx)) = "2" Or CStr(agstrShokuzaiTbl(0,xIdx)) = "3" Then%>
								<INPUT type="text" name="txtMongon<%=xIdx%>" maxlength="60" style="height: 20px; width: 350px; text-align:left" 
								value="<%=xMongonData%>" <%=xMongonDis%>>
							<%Else%>
								<INPUT type="hidden" name="txtMongon<%=xIdx%>" value="">
							<%End If%>
						</td>
					<%End If%>
					<INPUT type="hidden" name="hidTekiyoNM<%=xIdx%>" value=<%=agstrShokuzaiTbl(2,xIdx)%>>
					<% If CStr(agintPhase) = "1" Then %>
						<td nowrap bgcolor="<% = xBgcolor %>" align="left">
							<% = cfSetSpace(agstrShokuzaiTbl(9,xIdx)) %>
						</td>
					<%End If%>
					<INPUT type="hidden" name="hidTekiyoK<%=xIdx%>" value=<%=agstrShokuzaiTbl(0,xIdx)%>>
					<INPUT type="hidden" name="hidTaishoTbl<%=xIdx%>" value=<%=agstrShokuzaiTbl(19,xIdx)%>>
				</tr>
			<%Else%>
				<INPUT type="hidden" name="hidTekiyoCD<%=xIdx%>" value=0>
				<INPUT type="hidden" name="hidTekiyoNM<%=xIdx%>" value="">
				<INPUT type="hidden" name="txtMongon<%=xIdx%>" value="">
				<INPUT type="hidden" name="hidTekiyoK<%=xIdx%>" value=<%=agstrShokuzaiTbl(0,xIdx)%>>
			<%End If%>
		<%Next%>
	</table>
	<% If CStr(agintPhase) <> "1" Then %>
	<p>
	<table>
		<tr><td align="center">
			<table>
				<tr>
					<td align="center">
						<!-- Rev 13.9.6 edit 半角カンマチェック追加 
						<input type="button" value="登録" style="HEIGHT: 23px; WIDTH: 85px"
							onclick="javascript:if(confirm('登録しますか？')==false){return false;}else{if (afAddDateChk()){afSetDate('frmUpdate');frmUpdate.submit();}}"
								id="btnInsert" name="btnInsert" <%=xButtonDis%>>
					    -->
						<input type="button" value="登録" style="HEIGHT: 23px; WIDTH: 85px"
							onclick="javascript:if (afAddDateChk2()){if(confirm('登録しますか？')==false){return false;}else{if (afAddDateChk()){afSetDate('frmUpdate');frmUpdate.submit();}}}"
								id="btnInsert" name="btnInsert" <%=xButtonDis%>>
					</td>
					<td>&nbsp;</td>
					<td align="center">
						<input type="button" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px"
							 onclick="reset();" id="btnReset" name="btnReset" <%=xButtonDis%>>
					</td>
					<td>&nbsp;</td>
					<td align="center">
						<input type="button" value="閉じる" style="HEIGHT: 23px; WIDTH: 85px"
							onclick="parent.window.close();" id="btnClose" name="btnClose">
					</td>		
				</tr>
			</table>
		</td></tr>
	<% End If%>
<%'○○画面からの引継情報%>
	<INPUT type="hidden" name="hidPhase" value="0">	                                 <%'ﾌｪｰｽﾞ%>
	<INPUT type="hidden" name="hidTourokuFlg" value="">	                             <%'登録フラグ%>
	<INPUT type="hidden" name="hidTable" value="<%=agstrTable%>">	                 <%'テーブル名%>
	<INPUT type="hidden" name="hidSyokuzaiCd" value="">	                             <%'食材CD%>
	<INPUT type="hidden" name="hidSakuseiDate" value='<%=agstrSakuseiDate%>'>	     <%'作成日時%>
	<INPUT type="hidden" name="hidGyoCount" value=<%=ubound(agstrShokuzaiTbl,2)+1%>> <%'行数%>
	<INPUT type="hidden" name="hidMeishoFlg" value="<%=xMeishoFlg%>">	             <%'摘要名称フラグ%>
	<INPUT type="hidden" name="hidMongonFlg" value="<%=xMongonFlg%>">	             <%'摘要文言フラグ%>
	<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum %>">              <%'ﾚｺｰﾄﾞ番号%>
	<input type="hidden" name="hidKensakuHoukou" value="<%= agintKensakuHoukou%>">   <%'検索方向%>
	<input type="hidden" name="selKensu" value="<%= agintHyoujiKensu%>">             <%'検索方向%>
	</form>
	</table>
	</center>
<%
end sub
%>

<%
function afgetTekiyoNM(xShiiresakiCd,xCount,xGetFlg)
'************************************************************************
'*  関数名　　: function afgetTekiyoNM()
'*  版数　　　: 001
'*  機能概要　: 摘要名称データ取得/ワークテーブルより
'*  引数　　　: xShiiresakiCd:仕入先CD
'*  　  　　　: xCount:行(何行目か)
'*  　  　　　: xGetFlg:摘要名称を取得(SQL作成)するか否か(0:取得する 1:取得しない)
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim j

	afgetTekiyoNM = False
	
	If CStr(xGetFlg) = 0 Then
		'SQL作成		
		xStr = "SELECT M_摘要管理.摘要区分 "
		xStr = xStr & ",CASE WHEN M_摘要管理.摘要区分 IN (1,3) THEN M_摘要名称.摘要CD ELSE 0 END"
		xStr = xStr & ",CASE WHEN M_摘要管理.摘要区分 IN (1,3) THEN M_摘要名称.摘要名称 ELSE '' END"
		xStr = xStr & ",CASE WHEN M_摘要管理.摘要区分 = 3 THEN M_摘要名称.摘要文言 ELSE '' END"
		xStr = xStr & " FROM M_摘要名称 INNER JOIN M_摘要管理 "
		xStr = xStr & "                 ON M_摘要管理.企業CD = M_摘要名称.企業CD "
		xStr = xStr & "                 AND M_摘要管理.仕入先CD = M_摘要名称.仕入先CD "
		xStr = xStr & " WHERE M_摘要名称.企業CD = " & aglngKigyoCd
		xStr = xStr & " AND M_摘要名称.仕入先CD = " & xShiiresakiCd
		xStr = xStr & " ORDER BY 摘要CD"

		'検索データの取得
		agintTekiyoNMResult = cfMkArraySearchData(xStr,aglntTekiyoNMCnt,agstrTekiyoNMM,false)

		select case agintTekiyoNMResult
		case SQL_NG
		'DBエラー時処理
			Call csOutputLogTxt(err.number, "afgetTekiyoNM(update.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf270")
			Call asErrorHTML()
			exit function
		end select
	End If
%>
<script Language="JavaScript">
<!--
	wkTekiyoNM[<%=xCount%>] = new Array;
	for (i=0;i < 4;i++){wkTekiyoNM[<%=xCount%>][i] = new Array;}
	<% for j=0 to aglntTekiyoNMCnt - 1 %>
		wkTekiyoNM[<%=xCount%>][0][<%=j%>] = <%=agstrTekiyoNMM(0,j)%>; //摘要区分
		wkTekiyoNM[<%=xCount%>][1][<%=j%>] = <%=agstrTekiyoNMM(1,j)%>; //摘要CD
		wkTekiyoNM[<%=xCount%>][2][<%=j%>] = "<%=Replace(agstrTekiyoNMM(2,j),"\","\\")%>"; //摘要名称
		wkTekiyoNM[<%=xCount%>][3][<%=j%>] = "<%=Replace(agstrTekiyoNMM(3,j),"\","\\")%>"; //摘要文言
	<% next %>
//-->
</script>
<%
	afgetTekiyoNM = true
	
end function
%>

<%
function afgetShokuzaiData()
'************************************************************************
'*  関数名　　: function afgetShokuzaiData()
'*  版数　　　: 001
'*  機能概要　: 食材データ取得/発注Fおよび発注予定Fより
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2007/06/07 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim j
Dim xSql	'SQL
Dim xTable

	afgetShokuzaiData = False

'初回表示時のみWH_摘要文言設定のINSERT
If CStr(agstrTourokuFlg) <> "1" Then
	
	'HTML作成
	xSql = "INSERT INTO WH_摘要文言設定 "
	xSql = xSql & "(SESSIONID,作成日時,ID,企業CD,店舗CD,店舗名称,部門CD,部門名称,仕入先CD,仕入先名称,本部配送部門CD "
	xSql = xSql & ",発注日,納品日,大分類CD,中分類CD,企業食材CD,企業食材名称,規格名称,優先順位,発注数量 "
	xSql = xSql & ",対象ﾃｰﾌﾞﾙ,摘要文言設定,摘要区分,摘要CD,摘要名称,摘要文言) "
	
	'◆◆◆H_発注FおよびH_発注予定Fより食材データ取得◆◆◆
	'◆◆◆取得データをWH_摘要文言設定にINSERT◆◆◆
	xTable = "H_発注F"
	
	xSql = xSql & "SELECT '" & agstrWkID & "','" & agstrSakuseiDate & "'"
	xSql = xSql & ",ID,企業CD,店舗CD,店舗名称,部門CD,部門名称,仕入先CD,仕入先略称,本部配送部門CD,発注日,納品日"
	xSql = xSql & ",大分類CD,中分類CD,企業食材CD,企業食材名称,規格,優先順位,数量,対象ﾃｰﾌﾞﾙ"
	xSql = xSql & ",摘要,摘要区分,摘要CD,IsNull(摘要名称,''),IsNull(摘要文言,'') FROM ("
	
	For xIdx = 0 To 1
		If xIdx = 1 Then
			xTable = "H_発注予定F"
			xSql = xSql & " UNION "
		End If
		xSql = xSql & "(" 
		xSql = xSql & "SELECT IsNull(M_摘要管理.摘要区分,0) AS 摘要区分 "
		xSql = xSql & "," & xTable & ".摘要CD,M_摘要名称.摘要名称," & xTable & ".摘要文言 "
		xSql = xSql & "," & xTable & ".店舗CD,VM_企業店舗食材.店舗名称," & xTable & ".部門CD,M_部門.部門名称 "
		xSql = xSql & "," & xTable & ".仕入先CD,M_企業仕入先.仕入先略称," & xTable & ".本部配送部門CD "
		xSql = xSql & "," & xTable & ".発注日," & xTable & ".納品日 "
		xSql = xSql & "," & xTable & ".企業食材CD,VM_企業店舗食材.企業食材名称,VM_企業店舗食材.規格 "
		xSql = xSql & "," & xTable & ".ID "
		If xIdx = 0 Then 'H_発注F
			xSql = xSql & ",H_発注F.発注数量 数量,'H_発注F' 対象ﾃｰﾌﾞﾙ "
			xSql = xSql & "," & xTable & ".発注締ﾌﾗｸﾞ "
		Else 'H_発注予定F
			xSql = xSql & ",H_発注予定F.発注予定数量 数量,'H_発注予定F' 対象ﾃｰﾌﾞﾙ "
			xSql = xSql & ",CASE WHEN H_発注予定F.発注日 = '' THEN '0' ELSE '1' END 発注締ﾌﾗｸﾞ "
		End If
		xSql = xSql & "," & xTable & ".科目CD," & xTable & ".企業CD "
		
		xSql = xSql & ",CASE WHEN " & xTable & ".摘要CD <> 0 THEN '有' "
		xSql = xSql & " ELSE (CASE WHEN " & xTable & ".摘要文言 <> '' AND " & xTable & ".摘要文言 IS NOT NULL THEN '有' ELSE '' END) END 摘要"
		xSql = xSql & ",VM_企業店舗食材.大分類CD,VM_企業店舗食材.中分類CD "
		If CStr(aglngHBunruiCd) <> "0" Then
			xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
		Else
			xSql = xSql & ",9999 優先順位 "
		End If
		xSql = xSql & " FROM " & xTable
		xSql = xSql & " INNER JOIN VM_企業店舗食材 "
		xSql = xSql & "  ON " & xTable & ".企業CD = VM_企業店舗食材.企業CD "
		xSql = xSql & " AND " & xTable & ".店舗CD = VM_企業店舗食材.店舗CD "
		xSql = xSql & " AND " & xTable & ".企業食材CD = VM_企業店舗食材.企業食材CD "
		If CStr(aglngHBunruiCd) <> "0" Then
		'発注分類CDによる絞込み
			If left(aglngHBunruiCd,1) = "G" Then
			'業態発注分類
				xSql = xSql & " INNER JOIN (SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.* ,店舗.店舗CD FROM (SELECT * FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & ") AS 店舗 "
				xSql = xSql & "		 LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = 店舗.企業CD "
				xSql = xSql & "			   AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = 店舗.業態CD"
				xSql = xSql & "			   AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD =" & right(aglngHBunruiCd,len(aglngHBunruiCd)-1) & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ "
				xSql = xSql & "  ON " & xTable & ".企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
				xSql = xSql & " AND " & xTable & ".店舗CD = WK_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
				xSql = xSql & " AND " & xTable & ".企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			Else
			'発注分類(店舗)
				xSql = xSql & " INNER JOIN (SELECT * FROM M_ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " AND 発注分類CD = " & aglngHBunruiCd & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ "
				xSql = xSql & "  ON " & xTable & ".企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
				xSql = xSql & " AND " & xTable & ".店舗CD = WK_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
				xSql = xSql & " AND " & xTable & ".企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			End If
		End If
		'店舗名称/企業食材名称
		xSql = xSql & " LEFT JOIN M_企業仕入先 "
		xSql = xSql & "  ON " & xTable & ".企業CD = M_企業仕入先.企業CD "
		xSql = xSql & " AND " & xTable & ".仕入先CD = M_企業仕入先.仕入先CD "
		'部門名称
		xSql = xSql & " LEFT JOIN M_部門 "
		xSql = xSql & "  ON " & xTable & ".企業CD = M_部門.企業CD "
		xSql = xSql & " AND " & xTable & ".店舗CD = M_部門.店舗CD "
		xSql = xSql & " AND " & xTable & ".部門CD = M_部門.部門CD "	
		'摘要名称
		xSql = xSql & " LEFT JOIN M_摘要名称 "
		xSql = xSql & "  ON " & xTable & ".企業CD = M_摘要名称.企業CD "
		xSql = xSql & " AND " & xTable & ".仕入先CD = M_摘要名称.仕入先CD "
		xSql = xSql & " AND " & xTable & ".摘要CD = M_摘要名称.摘要CD "	
		'摘要区分
		xSql = xSql & " LEFT JOIN M_摘要管理 "
		xSql = xSql & "  ON " & xTable & ".企業CD = M_摘要管理.企業CD "
		xSql = xSql & " AND " & xTable & ".仕入先CD = M_摘要管理.仕入先CD "

		xSql = xSql & ")" 
	Next
	xSql = xSql & ") T_食材 "
	
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " AND 店舗CD = " & aglngTenpoCd 
	xSql = xSql & " AND 発注締ﾌﾗｸﾞ = 0 "
	xSql = xSql & " AND 部門CD = " & aglngBumonCd
	xSql = xSql & " AND 摘要区分 <> 0 "
	'科目CD
	If CStr(aglngKamokuCd) <> "0" Then
		xSql = xSql & " AND 科目CD = " & aglngKamokuCd
	End If
	'納品日
	If aglngNouhinbi <> "" Then
		xSql = xSql & " AND 納品日 = '" & aglngNouhinbi & "' "
	End If
	'企業食材CD
	If aglngShokuzaiCdF <> "" And aglngShokuzaiCdT <> "" Then
		xSql = xSql & " AND 企業食材CD BETWEEN '" & aglngShokuzaiCdF & "' AND '" & aglngShokuzaiCdT & "' "
	End If
	If aglngShokuzaiCdF <> "" And aglngShokuzaiCdT = "" Then
		xSql = xSql & " AND 企業食材CD >= '" & aglngShokuzaiCdF & "' "
	End If
	If aglngShokuzaiCdF = "" And aglngShokuzaiCdT <> "" Then
		xSql = xSql & " AND 企業食材CD <= '" & aglngShokuzaiCdT & "' "
	End If
	'企業食材名称
	If (Not IsNull(aglngShokuzaiNM)) And aglngShokuzaiNM <> "" Then
		xSql = xSql & " AND 企業食材名称 LIKE '%" & Trim(aglngShokuzaiNM) & "%' "
	End If
	'摘要
	If aglngTekiyou = "1" Then '摘要有
		xSql = xSql & " AND 摘要 = '有'"
	End If
	If aglngTekiyou = "2" Then '摘要無
		xSql = xSql & " AND 摘要 = '' "
	End If
	
	On Error Resume Next
	objConn.execute xSql

	'ｴﾗｰﾁｪｯｸ
	if err <> 0 then
		Call csOutputLogTxt(err.number, "afgetShokuzaiData(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf270")
		Call asDisplayMsg(900)
		exit function
	end if

End If

	'◆◆◆WH_摘要文言設定よりデータ取得◆◆◆
	' 0:摘要区分
	' 1:摘要CD
	' 2:摘要名称
	' 3:摘要文言
	' 4:店舗CD
	' 5:店舗名称
	' 6:部門CD
	' 7:部門名称
	' 8:仕入先CD
	' 9:仕入先略称
	'10:発注日
	'11:納品日
	'12:企業食材CD
	'13:企業食材名称
	'14:規格
	'15:数量
	'16:大分類CD
	'17:中分類CD
	'18:優先順位
	'19:対象テーブル
	'20:ID
	xSql = "SELECT 摘要区分,摘要CD,摘要名称,摘要文言,店舗CD,店舗名称,部門CD,部門名称 "
	xSql = xSql & ",仕入先CD,仕入先名称,発注日,納品日,企業食材CD,企業食材名称,規格名称,発注数量"
	xSql = xSql & ",大分類CD,中分類CD,優先順位,対象テーブル,ID "
	xSql = xSql & " FROM WH_摘要文言設定 "
	xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSakuseiDate & "'"
	if aglngHBunruiCd <> "0" then
	'発注分類選択有り
		xSql = xSql & " ORDER BY 納品日,優先順位,大分類CD,中分類CD,企業食材CD"
	Else
	'発注分類選択無し
		xSql = xSql & " ORDER BY 納品日,大分類CD,中分類CD,企業食材CD"
	End If

	'検索データの取得
	agintShokuzaiResult=cfMkSearchTbl(xSql,agintKensakuHoukou,agintHyoujiKensu,agintRcdNum,aglntShokuzaiCnt,agstrShokuzaiTbl,false)

	select case agintShokuzaiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		Call asDisplayMsg(2001)
		exit function
	case SQL_NG
	'DBエラー時処理
		Call csOutputLogTxt(err.number, "afgetShokuzaiData(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf270")
		Call asDisplayMsg(900)
		exit function
	end select

%>
<script Language="JavaScript">
<!--
	wkShokuzaiTbl= new Array;
	for (i=0;i < 1;i++){wkShokuzaiTbl[i] = new Array;}
	<% for j=0 to ubound(agstrShokuzaiTbl,2) %>
		wkShokuzaiTbl[0][<%=j%>] = "<%=Replace(agstrShokuzaiTbl(3,j),"\","\\")%>"; //摘要文言
	<% next %>
//-->
</script>
<%

	afgetShokuzaiData = true
	
end function
%>

<%
function afgetShokuzaiData2()
'************************************************************************
'*  関数名　　: function afgetShokuzaiData2()
'*  版数　　　: 001
'*  機能概要　: 食材データ取得/WH発注入力更新orWH_週間発注入力
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim xSql		            	'SQL文
Dim j
Dim xCount
Dim xTableData()
Dim xNextYoubi                  '明日の曜日

	afgetShokuzaiData2 = False
	
	'HTML作成
	' 0:摘要区分
	' 1:摘要CD
	' 2:摘要名称
	' 3:摘要文言
	' 8:仕入先CD
	'11:納品日
	'13:食材名
	'14:規格
	
	'WH_発注入力更新
	If agstrTable="WH_発注入力更新" Then
		xSql = "SELECT 摘要区分,摘要CD,IsNull(摘要名称,''),IsNull(摘要文言,''),0,0,0,0,仕入先CD,0,0,納品日,0,食材名,規格,0,0,0,0,0 "
		xSql = xSql & " FROM " & agstrTable
		xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & " AND 作成日時 = '" & agstrSakuseiDate & "'"
		xSql = xSql & " AND 食材CD = '" & agstrSyokuzaiCd & "'"
		xSql = xSql & " AND 摘要区分 <> 0 "
		xSql = xSql & " ORDER BY 納品日"

		'検索データの取得
		agintShokuzaiResult = cfMkArraySearchData(xSql,aglntShokuzaiCnt,agstrShokuzaiTbl,false)
		
		select case agintShokuzaiResult
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asDisplayMsg(2002)
			exit function
		case SQL_NG
		'DBエラー時処理
			Call csOutputLogTxt(err.number, "afgetShokuzaiData2(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf270")
			Call asDisplayMsg(900)
			exit function
		end select
	'WH_週間発注入力
	Else
		'1週間全て表示無なら、データ無しのメッセージ
		'（それ以前にリンクしてこないが。。。）
		If CStr(agstrDispFlg) = "0000000" Then
			'データ無し処理
			Call asDisplayMsg(500)
			exit function
		End If
		
		xSql = "SELECT 摘要区分,摘要CD0,IsNull(摘要名称0,''),IsNull(摘要文言0,''),納品日0 "
		xSql = xSql & " ,摘要CD1,IsNull(摘要名称1,''),IsNull(摘要文言1,''),納品日1 "
		xSql = xSql & " ,摘要CD2,IsNull(摘要名称2,''),IsNull(摘要文言2,''),納品日2 "
		xSql = xSql & " ,摘要CD3,IsNull(摘要名称3,''),IsNull(摘要文言3,''),納品日3 "
		xSql = xSql & " ,摘要CD4,IsNull(摘要名称4,''),IsNull(摘要文言4,''),納品日4 "
		xSql = xSql & " ,摘要CD5,IsNull(摘要名称5,''),IsNull(摘要文言5,''),納品日5 "
		xSql = xSql & " ,摘要CD6,IsNull(摘要名称6,''),IsNull(摘要文言6,''),納品日6 "
		xSql = xSql & " ,仕入先CD,食材名,規格 "
		xSql = xSql & " FROM " & agstrTable
		xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & " AND 作成日時 = '" & agstrSakuseiDate & "'"
		xSql = xSql & " AND 食材CD = '" & agstrSyokuzaiCd & "'"
		xSql = xSql & " AND 摘要区分 <> 0 "

		select case cfMkArraySearchData(xSql,xCount,xTableData,false)
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asDisplayMsg(2003)
			exit function
		case SQL_NG
		'DBエラー時処理
			Call csOutputLogTxt(err.number, "afgetShokuzaiData2(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf270")
			Call asDisplayMsg(900)
			exit function
		end select
		
		'発注日の曜日
		xNextYoubi = Weekday(DateAdd("d", 1, agstrSakuseiDate))
		
		aglntShokuzaiCnt = 0
		for xIdx = 0 To 6
			ReDim Preserve agstrShokuzaiTbl(20, xIdx)
			agstrShokuzaiTbl(0,xIdx) = xTableData(0,0)
			agstrShokuzaiTbl(1,xIdx) = xTableData(4*xIdx+1,0)
			agstrShokuzaiTbl(2,xIdx) = xTableData(4*xIdx+2,0)
			agstrShokuzaiTbl(3,xIdx) = xTableData(4*xIdx+3,0)
			agstrShokuzaiTbl(4,xIdx) = 0
			agstrShokuzaiTbl(5,xIdx) = 0
			agstrShokuzaiTbl(6,xIdx) = 0
			agstrShokuzaiTbl(7,xIdx) = 0
			agstrShokuzaiTbl(8,xIdx) = xTableData(29,0)
			agstrShokuzaiTbl(9,xIdx) = 0
			agstrShokuzaiTbl(10,xIdx) = 0
			
			'表示フラグ=1ならば、データ表示
			If CStr(Mid(agstrDispFlg, xIdx+1, 1)) = "1" Then
				agstrShokuzaiTbl(11,xIdx) = DateAdd("d", xIdx, agstrBaseday) '納品日(基点日より算出)
			Else
				agstrShokuzaiTbl(11,xIdx) = "none"
			End If
			
			agstrShokuzaiTbl(12,xIdx) = 0
			agstrShokuzaiTbl(13,xIdx) = xTableData(30,0)
			agstrShokuzaiTbl(14,xIdx) = xTableData(31,0)
			agstrShokuzaiTbl(15,xIdx) = 0
			agstrShokuzaiTbl(16,xIdx) = 0
			agstrShokuzaiTbl(17,xIdx) = 0
			agstrShokuzaiTbl(18,xIdx) = 0
			agstrShokuzaiTbl(19,xIdx) = 0
			agstrShokuzaiTbl(20,xIdx) = 0
		next
		
	End If

%>
<script Language="JavaScript">
<!--
	wkShokuzaiTbl= new Array;
	for (i=0;i < 1;i++){wkShokuzaiTbl[i] = new Array;}
	<% for j=0 to ubound(agstrShokuzaiTbl,2) %>
		wkShokuzaiTbl[0][<%=j%>] = "<%=Replace(agstrShokuzaiTbl(3,j),"\","\\")%>"; //摘要文言
	<% next %>
//-->
</script>
<%

	afgetShokuzaiData2 = true
	
end function
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: ワークテーブル登録処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim xSql		            	'SQL文
Dim xTekiyoCD
Dim xTekiyoNM
Dim xTekiyoM
Dim xShokuzaiCD
Dim xNouhinbi
Dim xTaishoTbl
Dim xUpdTekiyoCD

	afUpdate = False
		
	objConn.BeginTrans	'トランザクション開始
	
	'WH_発注入力更新/WH_摘要文言設定
	If agstrTable<>"WH_週間発注入力" Then
		'行数だけループ
		For xIdx=0 to Request("hidGyoCount") - 1
			xTekiyoCD = "hidTekiyoCD" & xIdx
			xTekiyoNM = "hidTekiyoNM" & xIdx
			xTekiyoM = "txtMongon" & xIdx
			xShokuzaiCD = "hidShokuzaiCd" & xIdx
			xNouhinbi = "hidNouhinbi" & xIdx
			xTaishoTbl = "hidTaishoTbl" & xIdx

			If CStr(Request(xTekiyoCD)) = "" Then
				xUpdTekiyoCD = 0
			Else
				xUpdTekiyoCD = Request(xTekiyoCD)
			End If
			'更新処理開始
			xSql = "UPDATE " & agstrTable & " SET"
			xSql = xSql & " 摘要CD=" & xUpdTekiyoCD
			xSql = xSql & ",摘要名称='" & Request(xTekiyoNM) & "'"
			xSql = xSql & ",摘要文言='" & Request(xTekiyoM) & "'"
			xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
			xSql = xSql & " AND 作成日時 = '" & agstrSakuseiDate & "'"
			
			If CStr(agintPhase) = "1" Then
				xSql = xSql & " AND 企業食材CD = '" & Request(xShokuzaiCD) & "'"
			Else
				xSql = xSql & " AND 食材CD = '" & agstrSyokuzaiCd & "'"
			End If
			
			xSql = xSql & " AND 納品日 = '" & Request(xNouhinbi) & "'"
			
			If agstrTable = "WH_摘要文言設定" Then
				xSql = xSql & " AND 対象テーブル = '" & Request(xTaishoTbl) & "'"
			End If
			xSql = xSql & " "
				
			On Error Resume Next
			objConn.execute xSql

			'ｴﾗｰﾁｪｯｸ
			if err <> 0 then
				Call csOutputLogTxt(err.number, "afUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf270")
				objConn.RollbackTrans 'ロールバック
				exit function
			end if

		Next
	'WH_週間発注入力
	Else
		'更新処理開始
		xSql = "UPDATE WH_週間発注入力 SET"
		xSql = xSql & " 摘要CD0=" & Request("hidTekiyoCD0")
		xSql = xSql & ",摘要名称0='" & Request("hidTekiyoNM0") & "'"
		xSql = xSql & ",摘要文言0='" & Request("txtMongon0") & "'"
		xSql = xSql & ",摘要CD1=" & Request("hidTekiyoCD1")
		xSql = xSql & ",摘要名称1='" & Request("hidTekiyoNM1") & "'"
		xSql = xSql & ",摘要文言1='" & Request("txtMongon1") & "'"
		xSql = xSql & ",摘要CD2=" & Request("hidTekiyoCD2")
		xSql = xSql & ",摘要名称2='" & Request("hidTekiyoNM2") & "'"
		xSql = xSql & ",摘要文言2='" & Request("txtMongon2") & "'"
		xSql = xSql & ",摘要CD3=" & Request("hidTekiyoCD3")
		xSql = xSql & ",摘要名称3='" & Request("hidTekiyoNM3") & "'"
		xSql = xSql & ",摘要文言3='" & Request("txtMongon3") & "'"
		xSql = xSql & ",摘要CD4=" & Request("hidTekiyoCD4")
		xSql = xSql & ",摘要名称4='" & Request("hidTekiyoNM4") & "'"
		xSql = xSql & ",摘要文言4='" & Request("txtMongon4") & "'"
		xSql = xSql & ",摘要CD5=" & Request("hidTekiyoCD5")
		xSql = xSql & ",摘要名称5='" & Request("hidTekiyoNM5") & "'"
		xSql = xSql & ",摘要文言5='" & Request("txtMongon5") & "'"
		xSql = xSql & ",摘要CD6=" & Request("hidTekiyoCD6")
		xSql = xSql & ",摘要名称6='" & Request("hidTekiyoNM6") & "'"
		xSql = xSql & ",摘要文言6='" & Request("txtMongon6") & "'"
		xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & " AND 作成日時 = '" & agstrSakuseiDate & "'"
		xSql = xSql & " AND 食材CD = '" & agstrSyokuzaiCd & "'"
		xSql = xSql & " "
		
		On Error Resume Next
		objConn.execute xSql

		'ｴﾗｰﾁｪｯｸ
		if err <> 0 then
			Call csOutputLogTxt(err.number, "afUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf270")
			objConn.RollbackTrans 'ロールバック
			exit function
		end if
			
	End If
	
	objConn.CommitTrans 'コミット
	
	afUpdate = true
	
end function
%>

<%
function afUpdateHattyuu()
'************************************************************************
'*  関数名　　: function afUpdateHattyuu()
'*  版数　　　: 001
'*  機能概要　: H_発注FおよびH_発注予定F・登録処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2007/06/09 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim xSql		            	'SQL文
Dim xCount
Dim xTableData()
Dim xCount2
Dim xTableData2()

	afUpdateHattyuu = False

	xSql = "SELECT ID,企業CD,企業食材CD,納品日,対象テーブル,摘要CD,摘要文言 "
	xSql = xSql & " FROM WH_摘要文言設定 "
	xSql = xSql & " WHERE SESSIONID = '" & agstrWkID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSakuseiDate & "'"

	select case cfMkArraySearchData(xSql,xCount,xTableData,false)
	case SQL_NG
	'DBエラー時処理
		Call csOutputLogTxt(err.number, "afUpdateHattyuu(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf270")
		Call asDisplayMsg(1001)
		exit function
	end select

	'更新チェック
	For xIdx=0 to xCount - 1
		If xTableData(4,xIdx) = "H_発注F" Then
			'他ﾕｰｻﾞからの更新ﾁｪｯｸ/締済みﾁｪｯｸ
			xSql = "SELECT 更新日付,締日時 FROM H_発注F "
			xSql = xSql & "WHERE ID = " & xTableData(0,xIdx)
			xSql = xSql & "AND ((更新日付 > '" & agstrSakuseiDate & "' AND 発注締ﾌﾗｸﾞ = 0) OR (締日時 <> '')) "
			xSql = xSql & "ORDER BY 締日時 DESC"
		Else
			'他ﾕｰｻﾞからの更新ﾁｪｯｸ
			xSql = "SELECT 更新日付,'' FROM H_発注予定F "
			xSql = xSql & "WHERE ID = " & xTableData(0,xIdx)
			xSql = xSql & "AND 更新日付 > '" & agstrSakuseiDate & "' "
		End If
		
		select case cfMkArraySearchData(xSql,xCount2,xTableData2,false)
		case SQL_SUCCESS
			if xTableData2(1,0)<>"" then
				'締済みの更新は不可
				Call asDisplayMsg(300)
				exit function
			else
				'他ユーザからの更新有り,更新は不可
				Call asDisplayMsg(400)
				exit function
			end if
			exit function
		case SQL_NG
			'DBエラー時処理
			Call csOutputLogTxt(err.number, "afUpdateHattyuu(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf270")
			Call asDisplayMsg(1002)
			exit function
		end select
			
	Next

	objConn.BeginTrans	'トランザクション開始
	
	'行数だけループ
	For xIdx=0 to xCount - 1

		'更新処理開始
		xSql = "UPDATE " & xTableData(4,xIdx) & " SET"
		xSql = xSql & " 摘要CD=" & xTableData(5,xIdx)
		xSql = xSql & ",摘要文言='" & xTableData(6,xIdx) & "'"
		xSql = xSql & ",ユーザID='" & Session("LogonID") & "'"
		xSql = xSql & ",更新日付='" & cfSetDatetime() & "'"
		xSql = xSql & " WHERE ID = " & xTableData(0,xIdx)
		xSql = xSql & " "

		On Error Resume Next
		objConn.execute xSql

		'ｴﾗｰﾁｪｯｸ
		if err <> 0 then
			Call csOutputLogTxt(err.number, "afUpdateHattyuu(update.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf270")
			Call asDisplayMsg(100)
			objConn.RollbackTrans 'ロールバック
			exit function
		end if

	Next	

	objConn.CommitTrans 'コミット
	
	afUpdateHattyuu = true
	
end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
		location.href="update.asp?errFlg=1&hidPhase=<%=agintPhase%>";
	//-->
	</script>
<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*              : agintPhase:1ならばボタン不要
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/06/04 Ver 7.6.4 新規作成  by Iiduka
'************************************************************************
Dim apstrMsg

	apstrMsg = afGetMessage(apintMsgCd)
	
%>
<% If CStr(agintPhase) = "1" Then %>
	<body onload="parent.fraCommand.afKensakuDisOff();"> 
<% Else %>
	<body>
<% End If %>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		<%If CStr(agintPhase) <> "1" Then%>
			<p>
			<input type="button" value="閉じる" style="HEIGHT: 23px; WIDTH: 85px"
				onclick="parent.window.close();" id="btnClose" name="btnClose">
			</td>
		<%End If%>
	</tr>
	</table>
</body>
</html>
<%
End Sub
%>

<%
Function afGetMessage(apintMsgCd)
'************************************************************************
'*  関数名      : afGetMessage()
'*  版数        : 001
'*  機能概要    : asDisplayMsg用のメッセージを返却する
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : asDisplayMsg用のメッセージ
'************************************************************************
	Select Case apintMsgCd
	Case 100
		afGetMessage = "登録に失敗しました"
	Case 200
		afGetMessage = "登録が完了しました"
	Case 300
		afGetMessage = "摘要文言の設定に失敗しました<BR>対象の発注データが既に発注締が行われている可能性があります"	
	Case 400
		afGetMessage = "摘要文言の設定に失敗しました<BR>対象の発注データが既に発注入力が完了していないかご確認ください"	
	Case 500
		afGetMessage = "摘要の設定が可能である納品日がありませんでした"	
	Case 900
		afGetMessage = "データベース接続エラー<br>(管理者に問い合わせてください)"
	Case else
		If (apintMsgCd >= 1000 And apintMsgCd < 2000) Then
			afGetMessage = "データベースエラー<br>(管理者に問い合わせてください)"
		ElseIf  (apintMsgCd >= 2000 And apintMsgCd < 3000) Then
			afGetMessage = "検索対象データがありませんでした"
		ElseIf  (apintMsgCd >= 3000 And apintMsgCd < 4000) Then
			afGetMessage = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		Else
			afGetMessage = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		End If
	End Select
End Function
%>
