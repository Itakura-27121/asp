<%
'************************************************************************
'*  ファイル名　  : javascript.asp
'*  機能概要　　　: 共通javascript関数
'*  備考　　　　　:
'*  更新履歴　　　: 2011/03/31 Ver 001 版数を001とする by 鈴木
'*                : Rev 12.2.23 二重押下防止処理追加 by 田坂
'************************************************************************
%>

<%
Sub asJavascriptKensaku_Webkit()
'************************************************************************
'*  関数名		: Sub asJavascriptKensaku_Webkit() 
'*  機能概要	: 検索画面のJavascript(WebKit向け)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2011/03/31 Ver 001 新規作成 by 鈴木
'*              : Rev 12.2.23 二重押下防止処理追加 by 田坂
'************************************************************************
	Dim xIdx
%>
<script Language="JavaScript">
<!--

// プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "週間発注入力" %>
	return true;
}

// 仕入先＆発注分類コンボの規定値設定
var xKiteiTbl = new Array;
<%For xIdx = 0 To UBound(agstrShiireDataTbl_Combo,2)%>
xKiteiTbl[<%=xIdx%>] = '<%=agstrShiireDataTbl_Combo(2,xIdx)%>';
<%Next%>

// 表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}

// ボタン表示セット
function asSetBtnDisp(checked)
{
	csSetCookie("DefaultBtnDisp",checked);
}

// デフォルト表示順設定
function asSetKensu()
{
	// 件数
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;
	// ボタン表示
	if (frmKensaku.chkBtnDisp != undefined) {
		var xBtnDispChecked
		xBtnDispChecked = csGetCookie("DefaultBtnDisp");
		frmKensaku.chkBtnDisp.checked = (xBtnDispChecked == "true");
	}
}

// 表示条件変更時処理
function afChgPhase(pPhase)
{
	frmKensaku.hidPhase.value      = pPhase;
	frmKensaku.hidDispJyoken.value = pPhase;
	afInnerHTML(pPhase);
	if (pPhase==1){
		frmKensaku.selBase_Year.value  = '<%=Left(Format(DateAdd("d",1,agstrHattyuDay),"yyyy/mm/dd"),4)%>'
		frmKensaku.selBase_Month.value = '<%=Mid(Format(DateAdd("d",1,agstrHattyuDay),"yyyy/mm/dd"),6,2)%>'
		frmKensaku.selBase_Day.value   = '<%=Right(Format(DateAdd("d",1,agstrHattyuDay),"yyyy/mm/dd"),2)%>'
	}else{
		frmKensaku.selBase_Year.value  = '<%=Left(agstrBaseDay,4)%>'
		frmKensaku.selBase_Month.value = '<%=Mid(agstrBaseDay,6,2)%>'
		frmKensaku.selBase_Day.value   = '<%=Right(agstrBaseDay,2)%>'
	}
	afGetYoubi();
}
function afInnerHTML(pPhase)
{
	if (pPhase==0){
		idHattyuDay.innerText = '<%= Right(agstrHattyuDay, 5) & "(" & WeekDayName(WeekDay(agstrHattyuDay),true) & ")"%>';
	} else {
		idHattyuDay.innerText = '<%= Right(agstrHattyuDay, 5) & "(" & WeekDayName(WeekDay(agstrHattyuDay),true) & ")"%>';
	}
}

// 検索開始
function KensakuKaishi(xWhich)
{
	if ($("#selHBunrui").val() == "") {
		alert("発注分類が選択されていません");
		return false;
	}
	
	<% csChkSQL    "document.frmKensaku.txtSyokuzai" %>
	<% csChkLength "document.frmKensaku.txtSyokuzai",50 %>	
	
	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.selBase_Year","document.frmKensaku.selBase_Month","document.frmKensaku.selBase_Day" %>
	
	document.frmKensaku.hidZumi.value = xWhich;

    //二重押下防止
	$("#tblKensaku").removeAttr("onclick");
	$("#tblHacchuzumiKensaku").removeAttr("onclick");

	document.frmKensaku.submit();
}

//曜日名表示
function afGetYoubi()
{
	document.frmKensaku.hidBaseDay.value = frmKensaku.selBase_Year.value + '/' + frmKensaku.selBase_Month.value + '/' + frmKensaku.selBase_Day.value
	<% csGetDayname "document.frmKensaku.selBase_Year", _
					"document.frmKensaku.selBase_Month", _
					"document.frmKensaku.selBase_Day","idYoubi" %>
	return true;
}

-->
</script>
<%
End Sub
%>
