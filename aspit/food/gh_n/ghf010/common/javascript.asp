<%
'************************************************************************
'*  ファイル名　  : javascript.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通javascript関数
'*  備考　　　　　:
'*  更新履歴　　　: 2011/03/16 Ver 001 版数を001とする by 神田
'************************************************************************
%>


<%
Sub asJavascriptCommand_Common()
'************************************************************************
'*  関数名		: Sub asJavascriptCommand_Common() 
'*  版数		: 001
'*  機能概要	: コマンド画面のJavascript(共通)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<script Language="JavaScript">
<!--
//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "発注条件設定" %>
	return true;
}
-->
</script>
<%
End Sub
%>


<%
Sub asJavascriptMeisai_Webkit()
'************************************************************************
'*  関数名		: Sub asJavascriptMeisai_Webkit() 
'*  版数		: 001
'*  機能概要	: 明細画面のJavascript(Webkitブラウザ向け)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>
<script Language="JavaScript">
<!--

//規定データ選択設定
wkSyokiHyojiTbl = new Array;
for (i=0;i < 8;i++){wkSyokiHyojiTbl[i] = new Array;}
<%For xIdx = 0 To UBound(agstrTenpoTbl, 2)%>
wkSyokiHyojiTbl[0][<%= xIdx%>] =  <%= agstrTenpoTbl(0,xIdx)%>;			//店舗CD
wkSyokiHyojiTbl[1][<%= xIdx%>] =  <%= agstrTenpoTbl(3,xIdx)%>;			//部門CD
wkSyokiHyojiTbl[2][<%= xIdx%>] = '<%= agstrTenpoTbl(4,xIdx)%>';			//発注分類CD
wkSyokiHyojiTbl[3][<%= xIdx%>] =  <%= agstrTenpoTbl(5,xIdx)%>;			//発注区分
wkSyokiHyojiTbl[4][<%= xIdx%>] =  <%= agstrTenpoTbl(7,xIdx)%>;			//初期表示
wkSyokiHyojiTbl[5][<%= xIdx%>] =  <%= CInt(agstrTenpoTbl(9,xIdx))%>;	//基点曜日
wkSyokiHyojiTbl[6][<%= xIdx%>] =  <%= CInt(agstrTenpoTbl(10,xIdx))-1%>; //切替曜日
wkSyokiHyojiTbl[7][<%= xIdx%>] =  <%= agstrTenpoTbl(11,xIdx)%>;			//ﾒﾆｭｰ表示
<%Next%>

//規定選択
function KiteiSentaku()
{
	var selectFlg;
	var SyokiTenpoCd='';
	
	for (i=0; i < <% = xIdx %>; i++){
		SyokiTenpoCd = '' + wkSyokiHyojiTbl[0][i]
		
		switch(SyokiTenpoCd.length){
			case 1:SyokiTenpoCd = '000' + SyokiTenpoCd;break;
			case 2:SyokiTenpoCd = '00' + SyokiTenpoCd;break;
			case 3:SyokiTenpoCd = '0' + SyokiTenpoCd;break;
			case 4:SyokiTenpoCd = '' + SyokiTenpoCd;break;
		}

		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			for (j=0; j < document.frmKoushin.selBumon.length; j++){
				if (wkSyokiHyojiTbl[1][i] == document.frmKoushin.selBumon.options[j].value){
					document.frmKoushin.selBumon.selectedIndex = j;
				}
			}
		}
		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			for (j=0; j < document.frmKoushin.selBunrui.length; j++){
				if (wkSyokiHyojiTbl[2][i] == document.frmKoushin.selBunrui.options[j].value){
					document.frmKoushin.selBunrui.selectedIndex = j;
				}
			}
		}
		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			document.frmKoushin.selBaseYoubi.value = wkSyokiHyojiTbl[5][i];
		}
		if (wkSyokiHyojiTbl[0][i] == document.frmKoushin.selTenpo.value.slice(0,4)){
			document.frmKoushin.selChangeYoubi.selectedIndex = wkSyokiHyojiTbl[6][i];
		}
	}
}

//部門ﾁｪｯｸ
function afChkBumon()
{	
	if (frmKoushin.chkSave.checked==false){
		if (frmKoushin.selBumon.length!=1){
			if (frmKoushin.selBumon.selectedIndex==0){
				alert('部門を指定して入力してください');
				frmKoushin.selBumon.focus();
				return false;
			}
		}
	}
	return true;
}

//発注日日付チェック&部門,発注分類が選択無しだったらNOSELECTを0に変換
function csChkDate()
{
	<% csChkDate "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay" %>
	//デフォルトより過去は禁止
	var FromDate = <% = Left(agstrHacchuDay,4) & Mid(agstrHacchuDay,6,2) & Right(agstrHacchuDay,2) %>;
	var ToDate   = document.frmKoushin.selYear.value + document.frmKoushin.selMonth.value + document.frmKoushin.selDay.value;
	if (eval(FromDate) > eval(ToDate)){
		alert("過去の発注日は入力できません");
		return false;
	}

<%If CStr(agintTenpoHonbuFlg) = "1" Then%>
	// 本部起動
	frmKoushin.hidTenpoHonbuFlg.value = frmKoushin.selTenpo.value.slice(frmKoushin.selTenpo.value.length-1,frmKoushin.selTenpo.value.length)
	xTemp = frmKoushin.selTenpo.value.slice(0,frmKoushin.selTenpo.value.length-1)
	frmKoushin.selTempDummy.value = xTemp
<%Else%>
	// 店舗起動
	frmKoushin.selTempDummy.value = frmKoushin.selTenpo.value
<%End If%>
	if (frmKoushin.selBumon.value == 'NOSELECT'){frmKoushin.selBumon.value = 0;}
	if (frmKoushin.selBunrui.value == 'NOSELECT'){frmKoushin.selBunrui.value = 0;}
	frmKoushin.hidSyokiHyoji.value = 0;
	
	//発注想定日の設定
//	frmKoushin.selYear.value  = jYear;
//	frmKoushin.selMonth.value = jMonth;
//	frmKoushin.selDay.value   = jDate;
	
	return true;
}

//曜日名取得
function csGetDayname(){

	<% csGetDayname "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay","WeekName" %>
}


-->
</script>
<%
End Sub
%>