<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/html.asp"-->
<!--#INCLUDE FILE="common/vbscript.asp"-->
<!--#INCLUDE FILE="common/javascript.asp"-->
<%
'************************************************************************
'*  ファイル名	: kensaku_iphone.asp
'*  機能概要	: 検索画面を表示(iPhone用)
'*  備考		:
'*  更新履歴	: 2011/03/25 Ver 001 新規作成 by 鈴木
'*				: Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'*              : Rev 12.6.7 PC以外の仕入先別発注入力で発注数が増えるバグを修正 by 田坂
'*              : Rev 13.2.25 食材名検索対応 by tamura
'************************************************************************
	
	'クッキー操作関数呼出
	Call csGetCookie
	Call csSetCookie
	
	'DB接続
	If Not cfConnectDatabase Then
		Call asMakeErrorHTML(99)
		Response.End()
	End If
	
	'メイン処理
	Call asMain		
	
	'DB接続解除
	Call cfCloseDatabase

%>

<%
Sub asMain
	
	'検索画面用のデータ取得
	If Not afGetKensakuData_Common Then
		Call asMakeErrorHTML(agintError)
		Exit Sub
	End If
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>



<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/26 Ver 001 版数を001とする  by 志藤
'*            : Rev 12.6.7 PC以外の仕入先別発注入力で発注数が増えるバグを修正 by 田坂
'*            : Rev 13.2.25 食材名検索対応 by tamura
'************************************************************************
	Dim xIdx
	Dim xBodyOnLoad
	
	'BODY読込み時処理設定
	xBodyOnLoad = "setTimeout(scrollTo(0,1),100);"
	If CInt(agDispPhase) = G_CON_PHASE_NOUHIN Then
		xBodyOnLoad = xBodyOnLoad & "csChgSecondListValue(frmKensaku.selHBunrui,0,xKiteiTbl[0],false,false,valHBunrui,txtHBunrui,cntHBunrui);"
	Else
		xBodyOnLoad = xBodyOnLoad & "csChgSecondListValue(frmKensaku.selHBunrui,frmKensaku.selShiiresaki.selectedIndex,xKiteiTbl[frmKensaku.selShiiresaki.selectedIndex],false,false,valHBunrui,txtHBunrui,cntHBunrui);"
	End If
	xBodyOnLoad = xBodyOnLoad & "asSetDefault();"
	
	'親子セレクトボックス設定
	cgstrSecondValueNm	= "valHBunrui"							'発注分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHBunrui"							'発注分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHBunrui"							'発注分類リスト組織上位毎カウント JAVA格納配列名
	Call csMoveArray(agstrShiireDataTbl_Combo,cgintFirst)		'配列セット(仕入先)
	Call csMoveArray(agstrHBunruiTbl_Combo,cgintSecond)			'配列セット(発注分類)
	Call csMakeSecondArray(agstrComboFlg,agstrComboCnt,0,0,1,2)	'Java配列セット
	Call csChgSecondListValue
%>
<html>
<head>
<%
'ヘッダ出力
Call asHTMLHeaderKensaku_Webkit(CInt(agDispPhase))
%>
</head>
<script Language="JavaScript">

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

// デフォルト値設定
function asSetDefault()
{
	// 件数
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;
	// ボタン表示
	var xBtnDispChecked
	xBtnDispChecked = csGetCookie("DefaultBtnDisp");
	frmKensaku.chkBtnDisp.checked = (xBtnDispChecked == "true");
	// 仕入先・発注分類の初期値設定
	<%If (CInt(agDispPhase) <> G_CON_PHASE_NOUHIN) And (agZenSearchShiiresakiCd <> "") Then%>
	$("#selShiiresaki").val("<%= agZenSearchShiiresakiCd%>")
	$("#selShiiresaki").change();
	<%End If%>
	<%If agZenSearchHBunruiCd <> "" Then%>
	$("#selHBunrui").val("<%= agZenSearchHBunruiCd%>")
	<%End If%>
	// 食材大分類の初期値設定
	<%If agZenSearchFoodDBunruiCd <> "" Then%>
    $("#selDaibunrui").val("<%= agZenSearchFoodDBunruiCd%>")
    <%End If%>
	
}

xKiteiTbl = new Array;
// 仕入先＆発注分類コンボの規定値設定
<%For xIdx = 0 To UBound(agstrShiireDataTbl_Combo, 2)%>
		xKiteiTbl[<%= xIdx%>] = '<%= agstrShiireDataTbl_Combo(2, xIdx)%>';
<%Next%>

//検索開始
function KensakuKaishi(xWhich)
{
	if ($("#selHBunrui").val() == "") {
		alert("発注分類が選択されていません");
		return false;
	}
	if ($("#hidKamokuCd").val() != 0) {
		if (confirm("科目 【" + $("#hidKamokuNm").val() + "】 が指定されていますが、よろしいですか？") == false) {
			return false;
		}
	}
	//食材名検索SQLチェック
	<% csChkSQL "document.frmKensaku.txtSyokuzaiName" %>
	
	var xPhase = "<% = Request("hidCommandPhase") %>";
	document.frmKensaku.hidZumiKensaku.value = xWhich;
	if (xPhase != "1" || xWhich == 2){
		document.frmKensaku.submit();
	}else{
		/*
		if (parent.fraMeisai.ChkKoushin()){
			parent.fraMeisai.document.frmKoushin.hidPhase.value=3;
			parent.fraMeisai.document.frmKoushin.hidSearchPhase.value=1;
			parent.fraMeisai.document.frmKoushin.action=parent.fraMeisai.document.frmKoushin.frmName.value;
			parent.fraMeisai.document.frmKoushin.submit();
		}
		*/
	}
}

//-->
</script>
<body OnLoad="<%= xBodyOnLoad%>" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<header class="global-header" style="height:35px">
    <!--#INCLUDE FILE="arrowbtn/arrowbtn_kensaku_iphone.asp"-->
</header>

<%
'戻るフォームの作成
Call asHTMLReturnForm_Webkit()
%>

<div class="global-main">
    <%Select Case CInt(agDispPhase)%>
    <%Case G_CON_PHASE_SHIIRE%>
	<form action="meisai_shiire.asp" method="POST" name="frmKensaku" target="_self" onsubmit="return false">
	<%Case G_CON_PHASE_NOUHIN%>
	<form action="meisai_nouhin.asp" method="POST" name="frmKensaku" target="_self" onsubmit="return false">
	<%Case G_CON_PHASE_SYOKUZAI%>
    <form action="meisai_syoku.asp" method="POST" name="frmKensaku" target="_self" onsubmit="return false">
	<%End Select%>
        <table class="tbl_radius tbl_shadow tbl_border" width="100%">
        <tr class="cell_searchtitle">
            <td width="100%" colspan="2">
                検索条件
            </td>
        </tr>
        <tr>
            <td class="cell_header" style="height:35px;width:90px;">発注想定日</td>
            <td class="cell_field"  style="height:35px;width:*;"><%= Mid(agstrHacchuDay,6,2) & "/" & Right(agstrHacchuDay,2) & "(" &  WeekDayName(WeekDay(agstrHacchuDay), True) & ")"%></td>
        </tr>
        <tr>
            <td class="cell_header" style="height:35px;">店舗名</td>
            <td class="cell_field"  style="height:35px;"><%= agstrTenpoNm%></td>
        </tr>
        <tr>
            <td class="cell_header" style="height:35px;">部門名</td>
            <td class="cell_field"  style="height:35px;"><%= agstrBumonNm%></td>
        </tr>
        <tr>
            <td class="cell_header" style="height:35px;">科目指定</td>
            <td class="cell_field"  style="height:35px;"><font color="red"><%= agstrKamokuNm %></font></td>
        </tr>
        <tr>
            <td class="cell_header">表示件数</td>
            <td class="cell_field">
                <select id="selKensu" name="selKensu" style="width:80px;" onchange="asSetDispCnt(this.value)">
                    <option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
					<option value="42">42</option>
					<option value="50">50</option>
					<option value="100">100</option>
                </select>件<br>
            </td>
        </tr>
        <tr>
            <td class="cell_header">発注分類</td>
            <td class="cell_field">
                <select id="selHBunrui" name="selHBunrui" style="width:100%;">
                </select>
                <input type="text" onfocus="this.blur();" style="width:30px; position:absolute; top:320px; left:-300px"><%'← 仕入先選択後すぐに発注分類にフォーカスさせないためのテキストボックス%>
            </td>
        </tr>
        <tr>
            <td class="cell_header">仕入先</td>
            <td class="cell_field">
                <%If CInt(agDispPhase) = G_CON_PHASE_NOUHIN Then%>
				<input type="hidden" id="selShiiresaki" name="selShiiresaki" value="<%= agstrShiireDataTbl_Hyoji(1,0)%>"><%= agstrShiireDataTbl_Hyoji(0,0)%>
				<%Else%>
				<select id="selShiiresaki" name="selShiiresaki" style="width:100%;" onchange="csChgSecondListValue(frmKensaku.selHBunrui,this.selectedIndex,xKiteiTbl[this.selectedIndex],false,false,valHBunrui,txtHBunrui,cntHBunrui);">
					<%If CInt(agDispPhase) = G_CON_PHASE_SYOKUZAI Then%>
					<option selected value="0">選択なし</option>
					<%End If%>
					<%For xIdx = 0 To UBound(agstrShiireDataTbl_Hyoji,2)%>
					<option value="<%= agstrShiireDataTbl_Hyoji(1,xIdx)%>"><%= agstrShiireDataTbl_Hyoji(0,xIdx)%></option>
					<%Next%>
				</select>
				<%End If%>
            </td>
        </tr>
        <tr>
            <td class="cell_header">食材大分類</td>
            <td class="cell_field">
                <select id="selDaibunrui" name="selDaibunrui" style="width:100%;">
				<option selected value="0">選択なし</option>
				<%If agstrDaibunruiDataTbl_Hyoji(1,0) <> "データ無し" Then%>
				<%For xIdx = 0 To UBound(agstrDaibunruiDataTbl_Hyoji, 2)%>
				<option value="<%= agstrDaibunruiDataTbl_Hyoji(1, xIdx) %>"><%= agstrDaibunruiDataTbl_Hyoji(0, xIdx) %></option>
				<%Next%>
				<%End If%>
				</select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">食材名</td>
            <td class="cell_field">
                <table width="100%">
                <tr>
                    <td width="10px">※</td>
                    <td width="*"><input type="text" style="width:100%" name="txtSyokuzaiName" value="<%= agZenSearchFoodName%>"></td>
                    <td width="10px">※</td>
                </tr>
                </table>
            </td>
        </tr>
        <tr>
            <td class="cell_header">入力補助</td>
            <td class="cell_field">
                <input type="checkbox" name="chkBtnDisp" value="1" onchange="asSetBtnDisp(this.checked)">ボタン表示
            </td>
        </tr>
        <tr class="cell_searchtitle">
            <td width="100%" colspan="2" align="right" style="padding:5 5 5 5;">
                <table>
                <tr>
                    <td>
                        <table width="100px" class="tblSearchBtn" onclick="KensakuKaishi(0);">
                        <tr>
                            <td><img src="../images/tablet/megane.png"></td>
                            <td>検　索</td>
                        </tr>
                        </table>
                    </td>
                    <td>
                        <table width="100px" class="tblSearchBtn" onclick="KensakuKaishi(2);">
                        <tr>
                            <td><img src="../images/tablet/megane.png"></td>
                            <td>発注済検索</td>
                        </tr>
                        </table>
                    </td>
                </tr>
                </table>
            </td>
        </tr>
        </table>
		<%'hidden項目%>
	    <input type="hidden" name="hidDispPhase"     value="<%= agDispPhase %>">
		<input type="hidden" name="hidPhase"         value="0">
		<input type="hidden" name="hidSearchPhase"   value="1">
		<input type="hidden" name="hidPageHoukou"    value="0">
		<input type="hidden" name="hidRecNum"        value="0">
		<input type="hidden" name="hidTenpoCd"       value="<%= aglngTenpoCd %>">
		<input type="hidden" name="hidHacchuDay"     value="<%= agstrHacchuDay %>">
		<input type="hidden" name="hidBumonCd"       value="<%= aglngBumonCd %>">
		<input type="hidden" id="hidKamokuCd" name="hidKamokuCd" value="<%= aglngKamokuCd %>">
		<input type="hidden" id="hidKamokuNm" name="hidKamokuNm" value="<%= agstrKamokuNm %>">
		<input type="hidden" name="hidTenpoHonbuFlg" value="<%= agintTenpoHonbuFlg %>">
		<input type="hidden" name="hidChkTime">
		<input type="hidden" name="hidHJyokyoWkTime" value="<%= Request("hidHJyokyoWkTime")%>">
		<%If Request("hidFlgBack") = "1" Then%>
		<!--戻るボタン押下時の引継値-->
		<input type="hidden" name="hidIchiranWkTime" value="<%= Request("hidIchiranWkTime") %>">
		<%Else%>
		<!--発注状況一覧からの引継値-->
		<input type="hidden" name="hidIchiranWkTime" value="<%= Request("hidWkTime") %>">
		<%End If%>
		<input type="hidden" name="hidZensyuRiyou"   value="<%= Request("hidZensyuRiyou") %>">
		<input type="hidden" name="hidMenuHyoji"     value="<%= Request("hidMenuHyoji") %>">
		<input type="hidden" name="hidZumiKensaku">
		<input type="hidden" name="hidJkbn"          value="<%= agintAutokbn%>">
		<input type="hidden" name="hidNouhinDay"     value="<%= agstrNouhinDay %>">
		<input type="hidden" name="hidSyokiHyoji"    value="<%= Request("hidSyokiHyoji") %>">
		<input type="hidden" name="hidFlgGhf010"     value="<%= Request("hidFlgGhf010") %>">
		<input type="hidden" name="hidHaisoPtn"      value="<%= apstrHaisoCd %>">
		<input type="hidden" name="hidNouhinKbn"     value="<%= apstrNouhinKbn %>">
		<input type="hidden" name="hidBaseDay"       value="<%= apstrDispBaseDay %>">
		<%If Request("hidIchiranTime") = "" Then%>
		<input type="hidden" name="hidIchiranTime"   value="<%= cfSetDatetime()%>">
		<%Else%>
		<input type="hidden" name="hidIchiranTime"   value="<%= Request("hidIchiranTime")%>">
		<%End If%>
		<input type="hidden" name="hidCON_TEKIYO"    value="<%= agDispOrder(0)%>">
		<input type="hidden" name="hidCON_SYOKUNM"   value="<%= agDispOrder(1)%>">
		<input type="hidden" name="hidCON_MENUSU"    value="<%= agDispOrder(2)%>">
		<input type="hidden" name="hidCON_AUTOSU"    value="<%= agDispOrder(3)%>">
		<input type="hidden" name="hidCON_TANKATANI" value="<%= agDispOrder(4)%>">
		<input type="hidden" name="hidCON_SU"        value="<%= agDispOrder(5)%>">
		<input type="hidden" name="hidCON_SUMISU"    value="<%= agDispOrder(6)%>">
		<input type="hidden" name="hidCON_HACHUTANI" value="<%= agDispOrder(7)%>">
		<input type="hidden" name="hidCON_IRISU"     value="<%= agDispOrder(8)%>">
		<input type="hidden" name="hidCON_NOUHIN"    value="<%= agDispOrder(9)%>">
		<input type="hidden" name="hidCON_HACHUHO"   value="<%= agDispOrder(10)%>">
		<input type="hidden" name="hidCON_ZAIKO"     value="<%= agDispOrder(11)%>">
		<input type="hidden" name="hidCON_HACHUTEN"  value="<%= agDispOrder(12)%>">
		<input type="hidden" name="hidCON_TEIRYO"    value="<%= agDispOrder(13)%>">
		<input type="hidden" name="hidCON_TEKISEI"   value="<%= agDispOrder(14)%>">
		<input type="hidden" name="hidCON_ANZEN"     value="<%= agDispOrder(15)%>">
		<input type="hidden" name="hidCON_HANEIDATE" value="<%= agDispOrder(16)%>">
		<input type="hidden" name="hidCON_TANKA"     value="<%= agDispOrder(17)%>">
		<input type="hidden" name="hidCON_KINGAKU"   value="<%= agDispOrder(18)%>">
		<input type="hidden" name="hidCON_ZENWEEK"   value="<%= agDispOrder(19)%>">
		<input type="hidden" name="hidCON_ZENDATE"   value="<%= agDispOrder(20)%>">
		<input type="hidden" name="hidCON_ZENSU"     value="<%= agDispOrder(21)%>">
		<input type="hidden" name="hidCON_SHIIRENM"  value="<%= agDispOrder(22)%>">
		<input type="hidden" name="hidCON_DAINM"     value="<%= agDispOrder(23)%>">
		<input type="hidden" name="hidCON_SYOKUCD"   value="<%= agDispOrder(24)%>">
	</form>
</div>

</body>
</html>
<%
End Sub
%>

<%
Sub asMakeErrorHTML(xErrCd)
'************************************************************************
'*  関数名　　: Sub asMakeErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: xErrCd : エラーコード
'*  備考　　　:
'*  更新履歴　: 2011/04/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xMsg
	xMsg = afGetErrorMessage_Common(xErrCd)
%>
<html>
<head>
<%
'ヘッダ読込み
Call asHTMLHeaderKensaku_Webkit(CInt(agDispPhase))
%>
</head>
<body OnLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<header class="global-header">
    <!--#INCLUDE FILE="arrowbtn/arrowbtn_kensaku_iphone.asp"-->
</header>

<%
'戻るフォームの作成
Call asHTMLReturnForm_Webkit()
%>

<div id="global-main">
	<table width="100%" height="100%">
	<tr>
		<td align="center" valign="center">
			<font class="fontErrorMessage" style="position:relative;top:-30px;"><%= xMsg%></font>
		</td>
	</tr>
	</table>
</div>

</body>
</html>
<%
End Sub
%>
