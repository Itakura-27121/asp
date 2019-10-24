<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/ajax/search_tenpo_kijunbi/kensaku_ipad.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*	ファイル名	: list_ipad.asp
'*	版数		: 008
'*	機能概要	: 検索条件表示
'*	備考		:
'*	更新履歴	: 2011/03/22 Rev 11.3.16 新規作成 by 神田
'*				: Rev 11.10.21 ﾏﾙﾁ端末対応(ｼﾞｰ/ｻﾞｰ/SVRも対応) by 神田
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
	
	'クッキー処理
	Call csGetCookie
	Call csSetCookie
	'親子ドロップダウンリスト
	Call csChgSecondListValue
	Call csChgThirdListValue
	
	'主処理
	Call asMain()
%>

<%
Sub asMain()
'************************************************************************
'*	関数名		: sub asMain()
'*	機能概要	: メイン処理
'*	引数		: 無し
'*	戻り値		: 
'*	備考		:
'*	更新履歴	: 2011/03/22 Rev 11.3.16 新規作成 by 神田
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'引継情報を変数に格納
	aplngKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintComType = CInt(Trim(CStr(Session("wk_ComType"))))
	apstrTenpoNm = Trim(CStr(Session("wk_BrcName")))
	apstrUserId  = Trim(CStr(Session("LogonID")))

	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(list.asp):DB接続エラー(" & err.Description & ")", "Error", SESSION("PROCID"))
		apintErrCd = 99
		Call asDispHTML()
		Exit Sub
	End If
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate(SESSION("WK_ComCD"), apstrLblNouhinbiDate) Then
		apstrLblNouhinbiDate = "納品日"
	End If
	
	'基点日取得
	If Not afGetKitenbi() Then
		Call cfCloseDatabase
		Call asDispHTML()
		Exit Sub
	End If
	
	'企業マスタを検索し、データを配列に格納
	If Not afGetKigyoM() Then
		Call cfCloseDatabase
		Call asDispHTML()
		Exit Sub
	End If

	'店舗マスタを検索し、データを配列に格納
	If Not afGetTenpo() Then
		Call cfCloseDatabase
		Call asDispHTML()
		Exit Sub
	End If

	'科目マスタを検索し、データを配列に格納
	If Not afGetKamoku() Then
		Call cfCloseDatabase
		Call asDispHTML()
		Exit Sub
	End If

	'部門マスタを検索し、データを配列に格納
	If Not afGetBumon() Then
		Call cfCloseDatabase
		Call asDispHTML()
		Exit Sub
	End If
	
	'仕入先マスタを検索し、データを配列に格納
	If Not afGetShiire() Then
		Call cfCloseDatabase
		Call asDispHTML()
		Exit Sub
	End If
	
	'表示内容の表示/非表示区分を取得
	If Not afGetDispNaiyou() Then
		Call cfCloseDatabase
		Call asDispHTML()
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
	'HTML生成
	Call asMakeHTML
	
End Sub

sub asMakeHTML
'************************************************************************
'*	関数名		: asMakeHTML() 
'*	機能概要	: 検索条件の表示
'*	引数		: 無し
'*	備考		: デフォルト値：システム日付
'*	更新履歴	: 2011/03/22 Rev 11.3.16 新規作成 by 神田
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
Dim xIdx
'初期値
Dim xSelKigyoVal	'企業
Dim xSelTenpoVal	'店舗
Dim xSelBumonVal	'部門
Dim xSelKamokuVal	'科目
Dim xSelShiireVal	'仕入先
'更新関数
Dim xSetSelTenpo	'店舗
Dim xSetSelBumon	'部門
Dim xSetSelKamoku	'科目
Dim xSetSelShiire	'仕入先
'設定
Dim xKigyoTitle		'企業名ﾀｲﾄﾙ
'日付
Dim xNowYear
Dim xNowMonth
Dim xNowDay
'発注コメント
Dim xHattyuCommentUseFlg'発注コメント使用区分
Dim xHattyuCommentDisp	'発注コメント表示判断 disable
Dim xSyuturyokuKubunRow	'出力区分 rowspan
	
	'システム日付取得
	xNowYear  = CLng(DatePart("yyyy",now))
	xNowMonth = CInt(DatePart("m",now))
	xNowDay   = CInt(DatePart("d",now))
	If CStr(Request("nmCalender")) <> "" Then
		xNowYear  = CLng(Left(Request("nmCalender"),4))
		xNowMonth = CLng(Mid(Request("nmCalender"),6,2))
		xNowDay   = CLng(Right(Request("nmCalender"),2))
	End If

	'引継項目取得
	xSelKigyoVal  = "null"
	xSelTenpoVal  = "null"
	xSelBumonVal  = "null"
	xSelKamokuVal = "null"
	xSelShiireVal = "null"
	If Cstr(Request("selKigyo")) <> "" And Cstr(Request("selKigyo")) <> "NOSELECT" Then
		xSelKigyoVal  = Clng(Request("selKigyo"))
	End If
	If Cstr(Request("selTenpo")) <> "" And Cstr(Request("selTenpo")) <> "NOSELECT" Then
		xSelTenpoVal  = Cstr(Request("selTenpo"))
	End If
	If Cstr(Request("selBumon")) <> "" And Cstr(Request("selBumon")) <> "NOSELECT" Then
		xSelBumonVal  = Cstr(Request("selBumon"))
	End If
	If Cstr(Request("selKamoku")) <> "" And Cstr(Request("selKamoku")) <> "NOSELECT" Then
		xSelKamokuVal  = Cstr(Request("selKamoku"))
	End If
	If Cstr(Request("selShiire")) <> "" And Cstr(Request("selShiire")) <> "NOSELECT" Then
		xSelShiireVal  = Cstr(Request("selShiire"))
	End If
	
	'更新関数のセット
	xSetSelTenpo  = ""
	xSetSelBumon  = ""
	xSetSelKamoku = ""
	xSetSelShiire = ""
	Select Case Cstr(SESSION("PROCID"))
		Case P_CON_HONBU
			If apintComType = 3 Then
				'本部起動
				xSetSelBumon  = "csChgSecondListValue(frmSearch.selBumon , frmSearch.selTenpo.selectedIndex, " & xSelBumonVal & ", false, true, valBumon, txtBumon, cntBumon);"
				xSetSelShiire = "csChgSecondListValue(frmSearch.selShiire, frmSearch.selTenpo.selectedIndex, '" & xSelShiireVal & "', false, true, valShiire, txtShiire, cntShiire);"
			End If
		Case P_CON_SEE,P_CON_SER
			xSetSelTenpo  = "csChgSecondListValue(frmSearch.selTenpo , frmSearch.selKigyo.selectedIndex, '" & xSelTenpoVal & "', false, false, valTenpo, txtTenpo, cntTenpo);"
			xSetSelKamoku = "csChgSecondListValue(frmSearch.selKamoku , frmSearch.selKigyo.selectedIndex, '" & xSelKamokuVal & "', false, true, valKamoku, txtKamoku, cntKamoku);"
			xSetSelBumon  = "csChgThirdListValue(frmSearch.selBumon , frmSearch.selKigyo.selectedIndex, frmSearch.selTenpo.selectedIndex, '" & xSelBumonVal & "', false, false, true, valBumon, txtBumon, cntBumon, '');"
			xSetSelShiire = "csChgThirdListValue(frmSearch.selShiire, frmSearch.selKigyo.selectedIndex, frmSearch.selTenpo.selectedIndex, '" & xSelShiireVal & "', false, false, true, valShiire, txtShiire, cntShiire, '');"
		Case P_CON_SVR
			xSetSelKamoku = "csChgSecondListValue(frmSearch.selKamoku, frmSearch.selTenpo.selectedIndex, " & xSelKamokuVal & ", false, true, valKamoku, txtKamoku, cntKamoku);"
			xSetSelBumon  = "csChgSecondListValue(frmSearch.selBumon , frmSearch.selTenpo.selectedIndex, '" & xSelBumonVal & "', false, true, valBumon, txtBumon, cntBumon);"
			xSetSelShiire = "csChgSecondListValue(frmSearch.selShiire, frmSearch.selTenpo.selectedIndex, '" & xSelShiireVal & "', false, true, valShiire, txtShiire, cntShiire);"
	End Select

	If Cstr(SESSION("PROCID")) = P_CON_SEE Then
		xKigyoTitle = "企業名(R)"
	End If
	If Cstr(SESSION("PROCID")) = P_CON_SER Then
		xKigyoTitle = "企業名(E)"
	End If

	'発注コメント表示判断
	xHattyuCommentUseFlg = 0
	for xIdx = 0 to apintShiireDataCnt -1
		if aparrShiireDataTbl(6,xIdx) = "1" then
			xHattyuCommentUseFlg = 1
			exit for
		end if
	next

'HTML生成開始
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>入荷予定/発注実績一覧</title>
<script type="text/javascript" src="<% = JQUERY_JS_PATH %>"></script>
<script type="text/javascript" src="<% = TABLET_JS_PATH %>"></script>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<%	'common_t用CSS・JavaScript読込
	Call csIncludeCommonCssHtmlHeader()
	Call csIncludeCommonJavascriptHtmlHeader()%>
<link rel="StyleSheet" type="text/css" href="<%=ORDER_STYLESHEET%>">
<style type="text/css" media="all">

/*スライドページ*/
#divSlideMeisai{
	padding:0px 15px 15px 15px;
}

h4 {
	margin:0px;
	padding:0px;
}

h5 {
	margin:0px;
	padding:0px 0px 0px 15px;
	color:red;
}

ul li {
	margin:0px 0px 0px 35px;
	padding:0px;
	list-style-type: square;
}

.numberCalender {
    width: 110px;
    text-align: left;
    padding-right:0px;
}

</style>

<script type="text/javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%'共通JavaScript関数%>
<%Call asJavaScript%>
</head>

<body onload="<%=xSetSelTenpo%><%=xSetSelKamoku%><%=xSetSelBumon%><%=xSetSelShiire%>afGetYoubi();afGetCookie(<%=apstrDipNaiyou%>);setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<%'*****初期表示(スライドしないページ)*****************************%>
<div id="divInitPage" class="slide activepage">

    <header class="global-header">
        <table height="100%" width="100%" valign="middle">
        <tr>
            <td align="left">
                <table>
                <tr>
                    <td>
                        <div id="divCloseBtn" style="; width:70px; height:48px; position:relative; top:0px; left:0px;">
                            <canvas id="cvsTopBtn" width="90px" height="48px"></canvas>
                            <font class="arrowBtn" onclick="if(afAskEnd()){frmLogin.submit();}">トップ</font>
                            <script>
                            <!--
                            cfArrowBoxFill("cvsTopBtn", 90, 48, 16, 4, "left");
                            cfArrowBoxStroke("cvsTopBtn", 90, 48, 16, 4, "left", "black");
                            -->
                            </script>
                        </div>
                    </td>
                    <td>
                        <div id="divCloseBtn2" style=";width:95px; height:48px; position:relative; top:0px; left:0px;">
                            <canvas id="cvsMenuBtn" width="95px" height="48px"></canvas>
                            <font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
                            <script>
                            <!--
                            cfArrowBoxFill("cvsMenuBtn", 94, 48, 16, 4, "left");
                            cfArrowBoxStroke("cvsMenuBtn", 94, 48, 16, 4, "left", "black");
                            -->
                            </script>
                        </div>
                    </td>
                </tr>
                </table>
            <td>
            <td align="right">
                <table width="130px" class="tblPageInfoBtn" onclick="cfSlidePage('divInitPage', 'divSlidePage_Detail', 'left');" align="right">
                <tr>
                    <td nowrap align="center" valign="middle">画面説明</td>
                    <td width="30px" align="right"><img src="../images/tablet/mark_next.gif" WIDTH="40" HEIGHT="40"></td>
                </tr>
                </table>
            </td>
        <tr>
        </table>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>

    </header>

    <div class="global-main">
    
    <form action="crw.asp" method="post" name="frmSearch" target="_self" onsubmit="return false;">
        <table width="100%" cellpadding="0" cellspacing="0">
        <tr>
            <td colspan="2">
                <table class="tbl_radius tbl_shadow tbl_border" width="100%" cellpadding="0" cellspacing="0">
                <tr class="cell_searchtitle">
                    <td colspan="4" align="center">
                        検索条件
                    </td>
                </tr>
                <%'出力区分(hidKubun) - 0:発注実績、1:納品予定%>
                <tr>
                    <td class="cell_header" width="15%" >
                        出力区分
                    </td>
                    <td class="cell_field" width="35%">
                     <input type="radio" name="radKubun" value="0" onclick="hidKubun.value=this.value" checked>発注実績
                     <input type="radio" name="radKubun" value="1" onclick="hidKubun.value=this.value">納品予定
                     <input type="hidden" name="hidKubun" value="0">
					<input type="hidden" name="hidHattyuCommentChkFlg">
					<input type="hidden" name="hidHattyuCommentUseFlg" value="<%=xHattyuCommentUseFlg%>">
					<%if xHattyuCommentUseFlg = 1 then%>
						<br>						
						<div id="divHattyuCommentCheckbox" style="display:<%=xHattyuCommentDisp%>;">
						<input type="checkbox" name="chkHattyuCommentDisp" onclick="asChkHattyuComment();">
						<label for="HattyuCommentCheckbox">
							発注コメント表示
						</label>
						</div>
					<%end if%>
                    </td>
				<%'表示単位(hidTani) - 0:発注単位、1:単価(在庫)単位%>
                    <td class="cell_header" width="15%">
                        表示単位
                    </td>
                    <td class="cell_field" width="35%">
					 <input type="radio" name="radTani" value="0" onclick="hidTani.value=this.value" checked>発注単位
					 <input type="radio" name="radTani" value="1" onclick="hidTani.value=this.value">単価(在庫)単位
					 <input type="hidden" name="hidTani" value="0">
                    </td>
                </tr>

			<%If apstrDipNaiyou = "1" Then%>
				<%'食材CD表示(hidDisp) - 0:非表示、1:表示%>
                <tr>
                    <td class="cell_header" width="15%">
                        食材CD表示
                    </td>
                    <td class="cell_field" width="*" colspan="3">
					 <input type="radio" name="radDisp" value="0" onclick="hidDisp.value=this.value" checked>非表示
					 <input type="radio" name="radDisp" value="1" onclick="hidDisp.value=this.value">表示
					 <input type="hidden" name="hidDisp" value="0">
                    </td>
				</tr>
				<input type="hidden" name="hidDispNaiyou" value="0">
			<%Else%>
				<%'食材CD表示(hidDisp) - 0:非表示、1:表示%>
                <tr>
                    <td class="cell_header" width="15%">
                        食材CD表示
                    </td>
                    <td class="cell_field" width="35%">
					 <input type="radio" name="radDisp" value="0" onclick="hidDisp.value=this.value" checked>非表示
					 <input type="radio" name="radDisp" value="1" onclick="hidDisp.value=this.value">表示
					 <input type="hidden" name="hidDisp" value="0">
                    </td>
				<%'表示内容(hidDispNaiyou) - 0:数量、1:金額%>
                    <td class="cell_header" width="15%">
                        表示内容
                    </td>
                    <td class="cell_field" width="35%">
                     <input type="radio" name="radDispNaiyou" value="0" onclick="hidDispNaiyou.value=this.value" checked>数量
                     <input type="radio" name="radDispNaiyou" value="1" onclick="hidDispNaiyou.value=this.value">金額
                     <input type="hidden" name="hidDispNaiyou" value="0">
                    </td>
                </tr>
			<%End If%>
				<%'基点納品日(selYear, selMonth, selDay, nmCalender[yyyy/mm/dd])、表示期間(selKikan)%>
				<input type="hidden" name="nmCalender">
                <tr>
                    <td class="cell_header" width="15%">
                        基点<% = apstrLblNouhinbiDate %>
                    </td>
                    <td class="cell_field" width="*" colspan="3">
	 					<select id="idSelYear" name="selYear" style="width:75px;" onChange="afGetYoubi();">
							<%For xIdx = (xNowYear - 1) To (xNowYear + 1)%>
							<option value="<%=xIdx%>" <%If xIdx = xNowYear Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%>
						</select>年
	 					<select id="idSelMonth" name="selMonth" style="width:60px;" onChange="afGetYoubi();">
							<%For xIdx = 1 To 12%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xNowMonth Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%> 
						</select>月
	 					<select id="idSelDay" name="selDay" style="width:60px;" onChange="afGetYoubi();">
							<%For xIdx = 1 To 31%>
							<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xNowDay Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%> 
						</select>日&nbsp;
						<font id="idYobi"></font>&nbsp;
						<img src="../images/calender.gif" valign="middle" class="point imgCalender" onclick="csSetCalender('idSelYear','idSelMonth','idSelDay','基点<% = apstrLblNouhinbiDate %>',null,afGetYoubi,'<%=Clng((xNowYear - 1))%>','<%=Clng((xNowYear + 1))%>');" WIDTH="15" HEIGHT="14">
                        から
                        <select style="width:60px;" name="selKikan">
						<%For xIdx = 1 To 7%>
							<option value="<%=xIdx%>" <%If xIdx = 7 Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
                        </select>
                        日間
                    </td>
                </tr>
			<%If Cstr(SESSION("PROCID")) = P_CON_SEE Or Cstr(SESSION("PROCID")) = P_CON_SER Then%>
                <tr>
                    <td class="cell_header" width="15%"><%=xKigyoTitle%></td>
                    <td class="cell_field" width="*" colspan="3">
                        <select style="width:100%;" id="idSelKigyo" name="selKigyo" onchange="<%=xSetSelTenpo%><%=xSetSelKamoku%><%=xSetSelBumon%><%=xSetSelShiire%>">
							<%Call csMakeList(aparrKigyoDataTbl, 0, 1, xSelKigyoVal, False, apintKigyoDataCnt)%>
                        </select>
                    </td>
                </tr>
			<%End If%>
			<%If Cstr(apintComType) <> CON_TENPO Then%>
				<%'店舗選択(selTenpo) - NOSELECT:選択無し、その他:選択店舗CD%>
                <tr>
                    <td class="cell_header_searchable" width="15%" onclick="cfSlidePage('divInitPage', 'divSearchPage_Tenpo2', 'left');">
                        店舗名<img src="../images/tablet/megane.png">
                    </td>
                    <td class="cell_field" width="35%">
                        <select style="width:100%;" id="selTenpo" name="selTenpo" onchange="<%=xSetSelKamoku%><%=xSetSelBumon%><%=xSetSelShiire%>">
						<%If Cstr(SESSION("PROCID")) = P_CON_HONBU Or Cstr(SESSION("PROCID")) = P_CON_SVR Then
							Call csMakeList(aparrTenpoDataTbl, 0, 1, xSelTenpoVal, False, apintTenpoDataCnt)
						End If%>
                        </select>
                    </td>
				<%'部門選択(selBumon) - NOSELECT:選択無し、その他:選択部門CD%>
                    <td class="cell_header" width="15%">
                        部門名
                    </td>
                    <td class="cell_field" width="35%">
                        <select style="width:100%;" name="selBumon">
                        </select>
                    </td>
                </tr>
			<%Else%>
				<input type="hidden" name="selTenpo" value="<%= aplngTenpoCd%>">
				<%'部門選択(selBumon) - NOSELECT:選択無し、その他:選択部門CD%>
                <tr>
                    <td class="cell_header" width="15%">
                        店舗名
                    </td>
                    <td class="cell_field" width="35%">
						<%=Session("wk_BrcName")%>
                    </td>
                    <td class="cell_header" width="15%">
                        部門名
                    </td>
                    <td class="cell_field" width="35%">
                        <select style="width:100%;" name="selBumon">
							<%Call csMakeList(aparrBumonDataTbl, 1, 2, xSelBumonVal, True, apintBumonDataCnt)%>
                        </select>
                    </td>
                </tr>
			<%End If%>
				<%'科目選択(selKamoku) - NOSELECT:選択無し、その他:選択科目CD%>
                <tr>
                    <td class="cell_header" width="15%">
                        科目名
                    </td>
                    <td class="cell_field" width="35%">
                        <select style="width:100%;" name="selKamoku">
						<%If Cstr(SESSION("PROCID")) = P_CON_HONBU Then
							Call csMakeList(aparrKamokuDataTbl, 0, 1, xSelKamokuVal, True, aparrKamokuDataCnt)
						End If
						If Cstr(SESSION("PROCID")) = P_CON_SVR Then%>
							<option value="NOSELECT" selected>選択なし</option>
					<%	End If%>
                        </select>
                    </td>
                <%'仕入先選択(selShiire) - NOSELECT:選択無し、その他:選択仕入先CD%>
                    <td class="cell_header" width="15%">
                        仕入先名
                    </td>
                    <td class="cell_field" width="35%">
                        <select style="width:100%;" name="selShiire">
                        <%If Cstr(SESSION("PROCID")) = P_CON_HONBU Then
							If apintComType <> 3 Then
								Call csMakeList(aparrShiireDataTbl, 1, 2, xSelShiireVal, True, apintShiireDataCnt)
							End If
						End If
						If Cstr(SESSION("PROCID")) = P_CON_SVR Then%>
							<option value="NOSELECT" selected>選択なし</option>
					<%	End If%>
                        </select>
                    </td>
                </tr>
                <%'出力順(hidOrder) - 0～6%>
                <input type="hidden" name="hidOrder" value="0">
                <tr>
                    <td class="cell_header" width="15%">
                        出力順
                    </td>
                    <td class="cell_field" width="*" colspan="3">
                        <select name="selSyuturyokuJyun" id="idSyuturyokuJyun" style="width:100%;" onchange="hidOrder.value=this.options[this.selectedIndex].value;">
							<option value="0">科目CD、食材CD</option>
							<option value="1">科目CD、仕入先CD、食材CD</option>
							<option value="2">科目CD、仕入先CD、大分類CD、食材CD</option>
							<option value="3">科目CD、仕入先CD、大分類CD、中分類CD、食材CD</option>
							<option value="4">仕入先CD、食材CD</option>
							<option value="5">仕入先CD、大分類CD、食材CD</option>
							<option value="6">仕入先CD、大分類CD、中分類CD、食材CD</option>
							<option value="7">食材CD、店舗CD</option>
							<option value="8">店舗CD、食材CD</option>
							<option value="9">店舗CD、大分類CD、食材CD</option>
							<option value="10">店舗CD、大分類CD、中分類CD、食材CD</option>
						<%If apstrDipNaiyou <> "1" Then%>
							<option value="11">仕入先CD、店舗CD</option>
							<option value="12">店舗CD、仕入先CD</option>
							<option value="13">仕入先CD</option>
						<%end if%>
							<option value="14">食材CD</option>
							<option value="15">大分類CD、食材CD</option>
							<option value="16">大分類CD、中分類CD、食材CD</option>
                        </select>
                    </td>
                </tr>
                <%'リセットボタン/検索実行/プレビューボタン%>
                <tr class="cell_searchtitle">
                    <td width="100%" colspan="4" align="right" style="padding:5 5 5 5;">
                        <table>
                        <tr>
                            <td>
                                <table width="100px" class="tblResetBtn" align="right" onclick="document.frmSearch.reset();afGetYoubi();afGetCookie(<%=apstrDipNaiyou%>);<%=xSetSelTenpo%><%=xSetSelKamoku%><%=xSetSelBumon%><%=xSetSelShiire%>">
                                <tr>
                                    <td>リセット</td>
                                </tr>
                                </table>
                            </td>
                            <td>
                                <table width="130px" class="tblPreviewBtn" onclick="document.frmSearch.hidMeisaiFlg.value=1;afPreview(0,0);">
                                <tr>
                                    <td><img style="width:32px; height:23px;" src="../ghr190/images/mark_search.gif" WIDTH="43" HEIGHT="31"></td>
                                    <td>検索実行</td>
                                    <input type="hidden" name="hidMeisaiFlg" value="0">
                                    <input type="hidden" name="selTenpoList">
                                </tr>
                                </table>
                            </td>
                            <td>
                                <table width="130px" class="tblPreviewBtn" onclick="afPreview(0,1);">
                                <tr>
                                    <td><img src="../ghr190/images/PDF.gif" WIDTH="100" HEIGHT="100"></td>
                                    <td>プレビュー</td>
                                </tr>
                                </table>
                            </td>
                        </tr>
                        </table>
                    </td>
                </tr>
                </table>
            </td>
        </tr>
        </table>
		<input type="hidden" name="hidPhase" value="0">
		<%If Cstr(SESSION("PROCID")) = P_CON_HONBU Or Cstr(SESSION("PROCID")) = P_CON_SVR Then%>
		<input type="hidden" name="selKigyo" value="<%= aplngKigyoCd%>">
		<%End If%>
	</form>
    </div>

</div>

<%'*****スライドするページ(項目詳細)*****************************%>
<div id="divSlidePage_Detail" class="slide">
    <header class="global-header">
        <table width="100%" border="0" cellspacing="0" cellpadding="0">
    	<tr>
    		<td>
    			<div id="divSlideBtn" style="width:80px; height:48px; position:relative; top:0px; left:0px;">
    				<canvas id="canvasSlideBtn" width="80px" height="48px"></canvas>
    				<font class="arrowBtn" onclick="cfSlidePage('divSlidePage_Detail', 'divInitPage', 'right');">&nbsp;&nbsp;戻&nbsp;る</font>
    				<script>
    				<!--
    					cfArrowBoxFill("canvasSlideBtn", 80, 48, 16, 4, "left");
    					cfArrowBoxStroke("canvasSlideBtn", 80, 48, 16, 4, "left", "dimgray");
    				-->
    				</script>
    			</div>
    		</td>
        </tr>
        </table>
    </header>

    <div id="divSlideMeisai">
    <table width="100%" align="center" class="tbl_radius tbl_border">
    <tr>
    	<td align="left" class="cell_header">
    	<h4>出力区分</h4>
    	</td>
    </tr>
    <tr>
    	<td align="left" class="cell_field">
    		<h5>発注実績</h5>
    		<ul>
    			<li>発注入力で入力した数量です(締前のデータも表示されます)。</li>
    			<li>週間発注入力分も含みます。</li>
    		</ul>
    		<h5>納品予定</h5>
    		<ul>
    			<li>締後の入荷予定です。仕入先様より発行した新規伝票も含みます。</li>
    		</ul>
    		<%if xHattyuCommentUseFlg = 1 then%>
    		<h5>発注コメント表示</h5>
    		<ul>
    			<li>入力された発注コメントを表示します。<br>以下条件が全て満たされた場合のみ表示されます。<br>&lt;条件&gt;<br>発注コメント表示&nbsp;：&nbsp;チェック有<br>表示内容&nbsp;：&nbsp;数量
    			<br>出力順&nbsp;：&nbsp;&quot;仕入先CD、食材CD&quot;
    			<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;または &quot;仕入先CD、大分類CD、食材CD&quot;
    			<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;または &quot;仕入先CD、大分類CD、中分類CD、食材CD&quot;<br></li>
    		</ul>
    		<%end if%>
    	</td>
    </tr>
    <tr>
    	<td align="left" class="cell_header">
    	<h4>出力順</h4>
    	</td>
    </tr>
    <tr>
    	<td align="left" class="cell_field">
    		<ul>
    			<li>表示される明細の出力順を選択します。「仕入先」が含まれている場合は仕入先の情報も表示します。また、「科目」が含まれている場合は科目の情報も表示します。</li>
    		</ul>
    	</td>
    </tr>
    <tr>
    	<td align="left" class="cell_header">
    	<h4>表示単位</h4>
    	</td>
    </tr>
    <tr>
    	<td align="left" class="cell_field">
    		<h5>発注単位</h5>
    		<ul>
    			<li>発注単位での数量を表示します。</li>
    			<li>入荷予定で発注単位を選択した場合、端数は四捨五入されます。</li>
    		</ul>
    		<h5>単価単位</h5>
    		<ul>
    			<li>単価単位(在庫単位)での数量を表示します。</li>
    			<li>単価単位(数量)=発注単位(数量)×発注入数</li>
    		</ul>
    	</td>
    </tr>
    <tr>
    	<td align="left" class="cell_header">
    	<h4>基点<% = apstrLblNouhinbiDate %></h4>
    	</td>
    </tr>
    <tr>
        <td align="left" class="cell_field">
            <ul>
                <li>指定した基点<% = apstrLblNouhinbiDate %>から1週間(7日間)のデータを表示します。</li>
            </ul>
        </td>
    </tr>
    </table>
    </div>
</div>

<!--▽▽▽▽▽▽▽▽ 店舗検索画面 ▽▽▽▽▽▽▽▽-->
<%
If Cstr(apintComType) <> CON_TENPO Then
	Call cfSearhTenpo_KensakuHtml(aplngKigyoCd, "selTenpo", "divInitPage", apstrKitenbi)
End If
%>
<%If Cstr(SESSION("PROCID")) = P_CON_SVR Then
	'店舗検索用の店舗区分%>
	<input type="hidden" id="hidCommonTenpoKubun" value="">
<%End If%>

<%
'***** common_t用背景div *****
Call csCommonDivHtml()
%>
<%'リストボックス連携のため 企業リストの値が9桁になっているため以下処理追加
  '同じ関数があるがこの定義で上書きされている%>
<%if Cstr(SESSION("PROCID")) = P_CON_SEE or Cstr(SESSION("PROCID")) = P_CON_SER then%>
<script type="text/javascript">
<!--
//------------------------------------------
// 店舗選択時処理
//------------------------------------------
function cfSearchTenpo_Select(xCode) {
var xValue
	if (xCode.substr(0,8)==<%=right("00000000" & aplngKigyoCd,8)%>){
		xValue = '0' + xCode;
	}else{
		xValue = '1' + xCode;
	}
	$("#selTenpo").val(xValue);
	if (document.getElementById("selTenpo").onchange != null) {
		document.getElementById("selTenpo").onchange();
	}
	cfSearchTenpo_Clear();
	cfSearchTenpo_Return();
}

function cfSearchTenpo_BeginSearch(xHoukou, xStartNum) {
	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#tblSearchTenpo_SearchBtn").css("opacity") != "1") {
		return;
	}
	
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmSearchTenpo.txtSearchTenpo_CodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmSearchTenpo.txtSearchTenpo_CodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmSearchTenpo.txtSearchTenpo_CodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmSearchTenpo.txtSearchTenpo_CodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmSearchTenpo.txtSearchTenpo_CodeFrom","document.frmSearchTenpo.txtSearchTenpo_CodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmSearchTenpo.txtSearchTenpo_Name" %>
	
	// Wait画像表示
	$("#divSearchTenpo_Wait").show();
	// 明細Div以下をクリア
	$("#divSearchTenpo_MeisaiBlock").html("");
	// 検索ボタンを使用不可に
    $("#tblSearchTenpo_SearchBtn").css("opacity", "0.3");
    
	// 検索入力値を取得
	var xDispMaxCnt    = $("#selSearchTenpo_Kensu").val();
	var xCodeFrom      = $("#txtSearchTenpo_CodeFrom").val();
	var xCodeTo        = $("#txtSearchTenpo_CodeTo").val();
	var xName          = $("#txtSearchTenpo_Name").val();
	var xKigyoCd       = <%= aplngKigyoCd%>;
	var xTenpoKubun    = '';
	
	//企業CDのSelectBoxがあるかどうかチェック
	if ($("#idSelKigyo").length){
		//存在する場合は、選択した企業CDを渡す
		xKigyoCd = $("#idSelKigyo").val();
		xKigyoCd = xKigyoCd.substr(1,8);
	}
	
	//店舗区分がある場合
	if ($("#hidCommonTenpoKubun").length){
		xTenpoKubun = $("#hidCommonTenpoKubun").val();
	}
	
	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	// 明細ページ読込み開始
	$("#divSearchTenpo_MeisaiBlock").load
		(  "../../common/ajax/search_tenpo_kijunbi/meisai_ipad.asp table"
		
		 , {  KigyoCode     : xKigyoCd
		    , DispMaxCnt    : xDispMaxCnt
		    , CodeFrom      : xCodeFrom
		    , CodeTo        : xCodeTo
		    , Name          : EscapeSJIS(xName)
		    , KensakuHoukou : xHoukou
		    , StartNum      : xStartNum
		    , Kijunbi       : '<%= apstrKitenbi%>'
		    , TenpoKubun    : xTenpoKubun
           }
         , function(text, status) {cfSearchTenpo_CallBack(text, status);}
        );
    
}
-->
</script>
<%end if%>


</body>

</html>
<%
End Sub

Sub asDispHTML()
'************************************************************************
'*	関数名		: asDispHTML() 
'*	機能概要	: ｴﾗｰ表示
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2011/03/22 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xErrMessage

	Select Case Cstr(apintErrCd)
		Case "0"
			xErrMessage = "企業マスタに必要なデータが存在しませんでした"
		Case "1"
			xErrMessage = "店舗マスタに必要なデータが存在しませんでした"
		Case "2"
			xErrMessage = "科目マスタに必要なデータが存在しませんでした"
		Case "3"
			xErrMessage = "選択可能な仕入先が存在しませんでした"
		Case Else
		'データベースエラー処理
			xErrMessage = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
	End Select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>入荷予定/発注実績一覧</title>
<script type="text/javascript" src="<% = JQUERY_JS_PATH %>"></script>
<script type="text/javascript" src="<% = TABLET_JS_PATH %>"></script>
<script type="text/javascript" src="../../common/javascript/calender_tablet.js"></script>
<link rel="StyleSheet" type="text/css" href="<%=ORDER_STYLESHEET%>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<body onLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">
<header class="global-header">
	<table height="100%">
	<tr>
		<td width="5px">
		</td>
		<td align="left">
			<div id="divCloseBtn" style="; width:70px; height:48px; position:relative; top:0px; left:0px;">
				<canvas id="cvsTopBtn" width="90px" height="48px"></canvas>
				<font class="arrowBtn" onclick="frmLogin.submit();">トップ</font>
				<script>
				<!--
				cfArrowBoxFill("cvsTopBtn", 90, 48, 16, 4, "left");
				cfArrowBoxStroke("cvsTopBtn", 90, 48, 16, 4, "left", "black");
				-->
				</script>
			</div>
		</td>
		<td align="left">
			<div id="divCloseBtn2" style=";width:95px; height:48px; position:relative; top:0px; left:0px;">
				<canvas id="cvsMenuBtn" width="95px" height="48px"></canvas>
				<font class="arrowBtn" onclick="frmMenu.submit();">メニュー</font>
				<script>
				<!--
				cfArrowBoxFill("cvsMenuBtn", 94, 48, 16, 4, "left");
				cfArrowBoxStroke("cvsMenuBtn", 94, 48, 16, 4, "left", "black");
				-->
				</script>
			</div>
		</td>
	<tr>
	</table>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>

</header>

<div id="ErrTable">
	<table width="100%" height="100%">
	<tr>
		<td align="center" valign="center">
			<font class="fontErrorMessage" style="position:relative;top:-100px;"><%=xErrMessage%></font>
		</td>
	</tr>
	</table>
</div>
</body>

<html>
<%
End Sub
%>
