<%@ Language=VBScript %><% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 画面を表示
'*  更新履歴	  : 2008/05/12 Rev 8.5.12  新規作成  by himehara
'*                : 2009/10/20 Rev 9.10.20 『発注想定日』を『納品日』に変更 by 鈴木
'*  備考　　　　　:
'************************************************************************
%>
<!-- Revision 9.10.20 -->
<%
	'■ 変数宣言
	Dim apintError		
	Dim aplngKigyoCd			'企業CD
	Dim aplngTenpoCd			'店舗CD
	Dim apstrPhase				'初回以降読込み時のみ"1"
'*********************************** upd-start Rev 9.10.20 By 鈴木 『発注想定日』を『納品日』に変更
	Dim apstrNouhinDay			'納品日
'	Dim agstrHacchuDay			'発注日付
'*********************************** upd-end   Rev 9.10.20 By 鈴木
	Dim apstrSelBumon			'前画面選択_部門
	Dim apstrSelKamoku			'前画面選択_科目	
	Dim apstrSelYear			'前画面選択_納品日(年)
	Dim apstrSelMonth			'前画面選択_納品日(月)
	Dim apstrSelDay				'前画面選択_納品日(日)
	Dim apstrSelKensu			'前画面選択_件数
	Dim apstrSelShiire			'前画面選択_仕入先
	Dim apstrSelBunrui			'前画面選択_食材大分類
	'セレクトボックス用変数
	Dim apstrBumonTbl()			'部門配列
	Dim aplngBumonCnt			'部門件数
	Dim apstrKamokuTbl()		'科目検索格納配列
	Dim aplngKamokuCnt			'科目検索件数
	Dim apstrLBunruiTbl()		'食材大分類配列
	Dim aplngLBunruiCnt			'食材大分類件数
	Dim apstrHattyuTbl()		'発注分類配列
	Dim aplngHattyuCnt			'発注分類件数
	Dim apstrHattyuTbl2(1,0)	'選択無しのみの発注分類
	Dim apstrKitei				'規定値の位置
	Dim apblnHattyuSelect		'発注分類一覧の「選択無し」を表示するか
	Dim apstrShiireTbl()		'仕入先配列
	Dim aglngShiireCnt			'仕入先件数
	
	
	SESSION("PROCID") = "GHF01p"	
	
	'メイン
	Call asMain
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'引継値の取得
	apstrPhase     = CStr(Request("hidPhase"))
	aplngKigyoCd   = Session("Wk_ComCD")		'企業CD
	aplngTenpoCd   = Session("Wk_BrcCD")		'店舗CD
	'前回選択値の取得
	apstrSelBumon  = CStr(Request("selBumon"))	'部門
	apstrSelKamoku = CStr(Request("selKamoku"))	'科目
	apstrSelYear   = CStr(Request("selYear"))	'納品日(年)
	apstrSelMonth  = CStr(Request("selMonth"))	'納品日(月)
	apstrSelDay    = CStr(Request("selDay"))	'納品日(日)
	apstrSelKensu  = CStr(Request("selKensu"))	'表示件数
	apstrSelBunrui = CStr(Request("selBunrui"))	'発注分類
	apstrSelShiire = CStr(Request("selSiire"))	'仕入先
	
	'DB接続
	If cfConnectDatabase = False Then
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
	'表示データ取得
	If afGetData() = False Then
		'DB接続解除
		Call cfCloseDatabase
		'エラー画面へ
		Call asDisplayMsg(apintError)
		Exit Sub
	End If

	'DB接続解除
	Call cfCloseDatabase
	
	'HTML作製
	Call asMakeHtml()
	
End Sub
%>



<%
Sub asMakeHtml()
'************************************************************************
'*  関数名　　: Sub asMakeHtml() 
'*  版数　　　: 001
'*  機能概要　: 検索画面表示HTMLを作製
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/05/12 Ver 001 版数を001とする  by himehara
'************************************************************************
	Dim i
	Dim xIdx
	Dim xstrStyleSheet
	
	
	'スタイルシート設定
	If Trim(Session("KaizoudoFlg")) = "0" Then
		xstrStyleSheet = PDA_GHF_S_STYLESHEET
	Else
		xstrStyleSheet = PDA_GHF_B_STYLESHEET
	End If
	
	'初回表示の場合の初期選択値を設定
	If apstrPhase <> "1" Then
		apstrSelYear  = Left(apstrNouhinDay, 4)
		apstrSelMonth = Mid(apstrNouhinDay,6,2)
		apstrSelDay   = Right(apstrNouhinDay,2)
		apstrSelKensu = "5"
	End If
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=xstrStyleSheet%>">
<script Language="JavaScript">
<!--

//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "発注条件設定" %>
	return true;
}

//更新
function afSelectSubmit(){
	frmMe.submit();
}

// ボタン押下時チェック
function asKensakuChk() {
	if (asChkDate()) {
		return asChkBumon();
	} else {
		return false;
	}
}

//日付妥当性チェック
function asChkDate()
{
	//日付チェック
	<% csChkDate "frmMe.selYear","frmMe.selMonth","frmMe.selDay" %>
	
	var nowWk = "<%=apstrNouhinDay%>";

	var setteiTime =  frmMe.selYear.value + "/" + frmMe.selMonth.value + "/" + frmMe.selDay.value  
	if (nowWk > setteiTime){
		alert("過去日付は入力できません");
		return false;
	}

	return true;
}

//部門選択チェック
function asChkBumon()
{
	if (frmMe.selBumon.length > 1) {
		var idx = frmMe.selBumon.selectedIndex
		var selectedValue = frmMe.selBumon.options[idx].value;
		if (idx == 0) {
			alert("部門を選択してください")
			return false;
		}
	}
	return true;
}

//
function asSendData(refPhase)
{
	var xBumonCd
	var xKamokuCd
	var xNouhinDate
	var xHyojiKensu
	var xHattyuBunruiCd
	var xShiiresakiCd
	var xDaibunruiCd
	var xScreenPhase

	if (frmMe.selBumon.value == "NOSELECT"){
		xBumonCd=0;
		} else {
		xBumonCd=frmMe.selBumon.value;
		}

	if (frmMe.selKamoku.value == "NOSELECT"){
		xKamokuCd=0;
		} else {
		xKamokuCd=frmMe.selKamoku.value;
		}
		
	xNouhinDate = frmMe.selYear.value + "/" + frmMe.selMonth.value + "/" + frmMe.selDay.value
	xHyojiKensu = frmMe.selKensu.value

	if (frmMe.selHattyu.value == "NOSELECT"){
		xHattyuBunruiCd=0;
		} else {
		xHattyuBunruiCd=frmMe.selHattyu.value;
		}
		
	if (frmMe.selSiire.value == "NOSELECT"){
		xShiiresakiCd=0;
		} else {
		xShiiresakiCd=frmMe.selSiire.value;
		}

	if (frmMe.selBunrui.value == "NOSELECT"){
		xDaibunruiCd=0;
		} else {
		xDaibunruiCd=frmMe.selBunrui.value;
		}

	xScreenPhase = refPhase
	
	frmMe.action='../ghf02p/default.asp?hidBumonCd='+ xBumonCd + '&hidKamokuCd=' + xKamokuCd + '&hidNouhinDate=' + xNouhinDate
				 + '&hidHyojiKensu=' + xHyojiKensu + '&hidHattyuBunruiCd=' + xHattyuBunruiCd + '&hidShiiresakiCd=' + xShiiresakiCd
				 + '&hidDaibunruiCd=' + xDaibunruiCd + '&hidScreenPhase=' + xScreenPhase
		 
	frmMe.submit();
	
}

function asOpen(){
	option = 'width=240,height=320;'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	subWin = window.open("aaa.html",'subWin',option)
}
-->
</script>
<style type="text/css">
	.zentai {vertical-align:middle}
</style>
</head>
<title>発注条件設定</title>

<body class="joukenBody">
<form name="frmMe" action="" method="POST" target="" style="margin:0; padding:0">
	<table WIDTH="100%" height="*" CELLSPACING="1" CELLPADDING="1" bordercolor="<%=ORDER_TABLE_BORDERCOLOR %>"
	       bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% =ORDER_TABLE_BORDERCOLORLIGHT %>" class = zentai>
	<tr>
		<td NOWRAP valign= "top" Align="center">
			<input type="BUTTON" class="kensaku" value="検索" onclick = "if(asKensakuChk()){asSendData(0);}" name=btnMenu style="WIDTH: 33%">
			<input type="BUTTON" class="kensaku" value="発注済検索" onclick = "if(asKensakuChk()){asSendData(1);}" name=btnMenu style="WIDTH: 33%">
			<input type="BUTTON" class="button" value="メニューへ" onclick="if(afAskEnd()){frmMenu.submit();}" name=btnMenu style=" WIDTH: 30%">
		</td>
	</tr>
	<tr>
	<td ALIGN="RIGHT" WIDTH="100%">
			<table WIDTH="100%" height="*" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<%=ORDER_TABLE_BORDERCOLOR %>"
				bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% =ORDER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td bgcolor="<%= ORDER_TABLE_TITLE %>" width="35%" nowrap align=left>
						<font color="white">部門名</font>
					</td>
					<td bgcolor="<%= ORDER_TABLE_FIELD %>" NOWRAP>
						<select name="selBumon" class="SELECT" style="WIDTH:100%" onchange="afSelectSubmit();">			
							<%Call csMakeList(apstrBumonTbl, 0, 1, apstrSelBumon, True, aplngBumonCnt)%>
						</select>
					</td>
				</tr>
				<tr>
					<td bgcolor="<%= ORDER_TABLE_TITLE %>" width="35%" nowrap align=left>
						<font color="white">科目</font>
					</td>
					<td bgcolor="<%= ORDER_TABLE_FIELD %>" NOWRAP>
						<select name="selKamoku" style="WIDTH:100%">			
							<%Call csMakeList(apstrKamokuTbl, 0, 1, apstrSelKamoku, True, aplngKamokuCnt)%>	
						</select>
					</td>
				</tr>
				<tr class="XDATE">
					<td bgcolor="<%= ORDER_TABLE_TITLE %>" width="35%" nowrap align=left>
						<font color="white">納品日</font></td>
					<td bgcolor="<%= ORDER_TABLE_FIELD %>">
						<table width="100%">
						<tr>
							<td>
								<select name="selYear" style="WIDTH:50%">
									<%For xIdx = CLng(Left(apstrNouhinDay, 4)) To CLng(Left(apstrNouhinDay, 4)) + 1%>
									<option value="<%= xIdx%>" <%If CStr(xIdx) = apstrSelYear Then Response.Write("selected") End If%>><%= xIdx%></option>
									<%Next%>
								</select><font class = "ymd">年<font>
							</td>
						</tr>	
						<tr>	
							<td>
								<select name="selMonth" style="WIDTH:35%">
									<%For xIdx = 1 to 12%>
									<option value="<%= Right("0" & xIdx,2)%>" <%If xIdx = CInt(apstrSelMonth) Then Response.Write("selected") End If%>><%= xIdx%></option>
									<%Next%>
								</select>
								<font class = "ymd">月<font>
								<select name="selDay" style="WIDTH:35%">
									<%For xIdx = 1 to 31%>
									<option value="<%= Right("0" & xIdx,2)%>" <%If xIdx = CInt(apstrSelDay) Then Response.Write("selected") End If%>><%= xIdx%></option>
									<%Next%>
								</select>
								<font class = "ymd">日<font>
							</td>
						</tr>
						</table>
					</td>
				</tr>						
				<tr height="20px">
					<td bgcolor="<%= ORDER_TABLE_TITLE %>" width="37%" nowrap align=left>
						<font color="white">表示件数</font>
					</td>
					<td bgcolor="<%= ORDER_TABLE_FIELD %>" NOWRAP>
						<select name="selKensu" style="WIDTH:50%">
							<option value="5"  <%If apstrSelKensu = "5"  Then Response.Write("selected") End If%>>5</option>
							<option value="10" <%If apstrSelKensu = "10" Then Response.Write("selected") End If%>>10</option>	
							<option value="15" <%If apstrSelKensu = "15" Then Response.Write("selected") End If%>>15</option>
							<option value="20" <%If apstrSelKensu = "20" Then Response.Write("selected") End If%>>20</option>
							<option value="25" <%If apstrSelKensu = "25" Then Response.Write("selected") End If%>>25</option>
							<option value="42" <%If apstrSelKensu = "42" Then Response.Write("selected") End If%>>42</option>
							<option value="50" <%If apstrSelKensu = "50" Then Response.Write("selected") End If%>>50</option>
						</select>
					</td>
				</tr>
				<tr height="20px">
					<td bgcolor="<%= ORDER_TABLE_TITLE %>" width="37%" nowrap align=left>
						<font color="white">発注分類</font>
					</td>
					<td bgcolor="<%= ORDER_TABLE_FIELD %>" NOWRAP>
						<select name="selHattyu" style="WIDTH:100%">			
							<%
							'発注分類セレクト作製
							If aplngHattyuCnt = 0 Then
								'発注分類一覧が１件もない場合
								Call csMakeList(apstrHattyuTbl2,0,1,null,FALSE,1)
							Else
								'発注分類一覧が存在する場合
								If apstrPhase <> "1" Then
									'初回表示の場合
									If aplngBumonCnt < 1 Then
										'部門一覧が存在しない場合、発注分類一覧を表示
										Call csMakeList(apstrHattyuTbl, 0, 1, Null, apblnHattyuSelect, 1)
									Else
										'部門一覧が存在する場合、発注分類一覧は選択無しのみ表示
										Call csMakeList(apstrHattyuTbl2, 0, 1, Null, False, 1)
									End If
								Else
									'更新表示の場合
									'*********************************** upd-start Ver 002 By 鈴木
									'If (aplngBumonCnt > 1) And ((apstrSelBumon = "") Or (apstrSelBumon = "NOSELECT")) Then
									If ((aplngBumonCnt > 1) And ((apstrSelBumon = "") Or (apstrSelBumon = "NOSELECT"))) _
											AND ((aglngShiireCnt > 1) And ((apstrSelShiire = "") Or (apstrSelShiire = "NOSELECT"))) Then
									'*********************************** upd-end   Ver 002 By 鈴木
										'部門・仕入先ともに存在し選択無しの場合、発注分類は選択無しのみ表示
										Call csMakeList(apstrHattyuTbl2, 0, 1, Null, False, 1)
									Else
										'上記以外の場合、発注分類一覧を表示
										Call csMakeList(apstrHattyuTbl, 0, 1, apstrKitei, apblnHattyuSelect, aplngHattyuCnt)
									End If
								
								End If
							End If
							%>
						</select>
					</td>
				</tr>
				<tr height="20px">
					<td bgcolor="<%= ORDER_TABLE_TITLE %>" width="37%" nowrap align=left>
						<font color="white">仕入先</font>
					</td>
					<td bgcolor="<%= ORDER_TABLE_FIELD %>" NOWRAP>
						<select name="selSiire" style="WIDTH:100%" onchange="afSelectSubmit();">			
							<%Call csMakeList(apstrShiireTbl, 0, 1, apstrSelShiire, True, aglngShiireCnt)%>	
						</select>
					</td>
				</tr>
				<tr height="20px">
					<td bgcolor="<%= ORDER_TABLE_TITLE %>" width="37%" nowrap align=left>
						<font color="white">食材大分類</font>
					</td>
					<td bgcolor="<%= ORDER_TABLE_FIELD %>" NOWRAP>
						<select name="selBunrui" style="WIDTH:100%">			
							<%Call csMakeList(apstrLBunruiTbl, 0, 1, apstrSelBunrui, True, aplngLBunruiCnt)%>	
						</select>
					</td>
				</tr>
			</table>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidPhase" value="1">
</form>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidType=<%=CON_HONBU%>" method="POST" name="frmMenu" target="_parent">
</form>
</body>
</html>
<%
End Sub
%>


<%
Function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2008/05/12 Ver 001 版数を001とする  by himehara
'*          　: 2009/10/20 Ver 002 『発注予定日』を『納品日』に変更 by 鈴木
'************************************************************************
	Dim xSql 
	Dim xSql2 
	Dim xstrTemp
	Dim xIdx 
	Dim xBumon
	Dim xSiire
	Dim wkBumon
	Dim wkSiire
	Dim xstrBumonFlg
	
	afGetData = False
	
	'■ 部門一覧取得
	xSql = ""
	xSql = xSql & "SELECT 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "  FROM M_部門"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
	xSql = xSql & "   AND 店舗CD=" & aplngTenpoCd 
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       部門CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngBumonCnt, apstrBumonTbl, False)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "asGetData(default.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf01p")	
			apintError = 99
			Exit Function
	End Select
	
	'■ 科目一覧取得
	xSql = ""
	xSql = xSql & "SELECT 科目CD"
	xSql = xSql & "     , 科目名称"
	xSql = xSql & "  FROM M_科目"
	xSql = xSql & " WHERE 企業CD   = " & aplngKigyoCd
	xSql = xSql & "   AND 集計区分 = 0"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       科目CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngKamokuCnt, apstrKamokuTbl, False)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "asGetData(default.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf01p")	
			apintError = 99
			Exit Function
	End Select

	'■ 発注日切替時間を取得し、納品日を設定する
	xSql = ""
	xSql = xSql & "SELECT 発注日切替時間"
	xSql = xSql & "  FROM M_ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE ID = 1"
	Select Case cfGetSearchData(xSql, xstrTemp, False)
		Case SQL_DATA_NONE
			'なし
			apintError = 1
			Call csOutputLogTxt(err.number, "asGetData(meisai.asp):M_ｺﾝﾄﾛｰﾙに設定が存在しません【SQL】" & xSql, "Error","ghf010")	
			Exit Function
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf010")	
			apintError = 99
			Exit Function
	End Select
	'現在時間と切替時間によって納品日を設定する
	If CStr(xstrTemp) > Format(Now(), "hh:nn") Then
		'現在時間が切替時間より前の場合、システム日付
		apstrNouhinDay = Format(Now(), "yyyy/mm/dd")
	Else
		'現在日付が切替時間以降の場合、システム日付+1日
		apstrNouhinDay = Format(DateAdd("d", 1, now()), "yyyy/mm/dd")
	End If
	
	'■ 食材大分類一覧取得
	xSql = ""
	xSql = xSql & "SELECT 大分類CD"
	xSql = xSql & "     , 大分類名称"
	xSql = xSql & "  FROM M_大分類"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       大分類CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngLBunruiCnt, apstrLBunruiTbl, False)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "asGetData(default.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf01p")	
			apintError = 99
			Exit Function
	End Select

	'■ 発注分類一覧取得
	
	'「選択無し」の表示フラグを取得
	xSql = ""
	xSql = xSql & "SELECT OB選択表示区分"
	xSql = xSql & "  FROM M_発注入力項目設定"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	'SQL実行
	Select Case cfGetSearchData(xSql, xstrTemp, objConn)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "asGetData(default.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf01p")	
			apintError = 99
			Exit Function
	End Select
	apblnHattyuSelect = (xstrTemp <> "1")
		  
	'部門条件検索
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "  FROM M_部門発注分類選択"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd
	xSql = xSql & "   AND 部門CD = " & apstrSelBumon
	Call cfGetSearchData(xSql, wkBumon, objConn)

	'仕入条件検索
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "  FROM M_発注分類選択"
	xSql = xSql & " WHERE 企業CD   = " & aplngKigyoCd
	xSql = xSql & "   AND 店舗CD   = " & aplngTenpoCd
	If (apstrSelShiire = "") Or (apstrSelShiire="NOSELECT") Then
		xSql = xSql & "   AND 仕入先CD = 0"
	Else
		xSql = xSql & "   AND 仕入先CD = " & Right(apstrSelShiire, 4)
	End If
	Call cfGetSearchData(xSql, wkSiire, objConn)

	xBumon = apstrSelBumon
	xSiire = apstrSelShiire
	
	xstrBumonFlg = "0"
'*********************************** upd-start Ver 002 By 鈴木
	if aplngBumonCnt = 0 then
		xBumon = empty
	end if
	if cstr(wkSiire) <> empty then
		xstrBumonFlg = "1"
	end if
'	if aplngBumonCnt = 0 then
'		xBumon = empty
'	end if
'	if cstr(wkSiire) = empty then
'		xSiire = empty
'		if cstr(wkBumon) = empty then
'			xBumon = empty
'		end if
'	else
'		if cstr(wkBumon) = empty then
'			xBumon = empty
'		end if		
'		xstrBumonFlg = "1"
'	end if
'*********************************** upd-end   Ver 002 By 鈴木
		
	xSql =        " SELECT '0' + RIGHT('0000' + CONVERT(VARCHAR,M_発注分類.発注分類CD),4) 発注分類CD,発注分類名称,"
	
'*********************************** upd-start Ver 002 By 鈴木
	xSql2 = ""
	if xSiire <> empty and xSiire<>("NOSELECT") then
		xSql = xSql & " M_発注分類選択.規定値ﾌﾗｸﾞ"
		xSql2 = ",M_発注分類選択.規定値ﾌﾗｸﾞ"
	else
		xSql = xSql & " 0 規定値ﾌﾗｸﾞ"
	end if
'	if (xBumon = empty or xBumon = "NOSELECT") and (xSiire = empty or xSiire = "NOSELECT") then
'			xSql = xSql & " 0 規定値ﾌﾗｸﾞ"
'	else	
'		if xBumon <> empty and xBumon<>("NOSELECT") and xstrBumonFlg = "0" then
'			xSql = xSql & " M_部門発注分類選択.規定値ﾌﾗｸﾞ"
'			xSql2 = " M_部門発注分類選択.規定値ﾌﾗｸﾞ"
'		else if xSiire <> empty and xSiire<>("NOSELECT") then
'			xSql = xSql & " M_発注分類選択.規定値ﾌﾗｸﾞ"
'			xSql2 = " M_発注分類選択.規定値ﾌﾗｸﾞ"
'			end if
'		end if	
'	end if
'*********************************** upd-end   Ver 002 By 鈴木

	xSql = xSql & " FROM M_発注分類 " 
		
	if xBumon <> empty and xBumon <> "NOSELECT" then
		xSql = xSql & " INNER JOIN M_部門発注分類選択"
		xSql = xSql & " ON M_発注分類.企業CD = M_部門発注分類選択.企業CD"
		xSql = xSql & " AND M_発注分類.店舗CD = M_部門発注分類選択.店舗CD"
		xSql = xSql & " AND M_発注分類.発注分類CD = M_部門発注分類選択.発注分類CD"
	end if
		
	if xSiire <> empty and xSiire <> "NOSELECT" then
		xSql = xSql & " INNER JOIN M_発注分類選択"
		xSql = xSql & " ON M_発注分類.企業CD = M_発注分類選択.企業CD"
		xSql = xSql & " AND M_発注分類.店舗CD = M_発注分類選択.店舗CD"
		xSql = xSql & " AND M_発注分類.発注分類CD = M_発注分類選択.発注分類CD"
	end if
		
	xSql = xSql & " WHERE M_発注分類.企業CD=" & aplngKigyoCd & " AND M_発注分類.店舗CD=" & aplngTenpoCd
		
	if xBumon <> empty and xBumon <> "NOSELECT" then 'AND xstrBumonFlg = "0" then
		xSql = xSql & " AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ=1 "
		xSql = xSql & " AND M_部門発注分類選択.部門CD=" & xBumon
	end if
			
	if xSiire <> empty and xSiire <> "NOSELECT" then
		xSql = xSql & " AND M_発注分類選択.業店判断ﾌﾗｸﾞ=1 "
		xSql = xSql & " AND M_発注分類選択.仕入先CD=" & Right(xSiire,8)
	END IF

'*********************************** upd-start Ver 002 By 鈴木
	xSql = xSql & " GROUP BY M_発注分類.発注分類CD,発注分類名称" & xSql2
'	if (xBumon = empty or xBumon = "NOSELECT") and (xSiire = empty or xSiire = "NOSELECT") then
'		xSql = xSql & " GROUP BY M_発注分類.発注分類CD,発注分類名称 "
'	else
'		xSql = xSql & " GROUP BY M_発注分類.発注分類CD,発注分類名称," & xSql2
'	end if
'*********************************** upd-end   Ver 002 By 鈴木

	xSql = xSql & " UNION "
	xSql = xSql & " SELECT '1' + RIGHT('0000' + CONVERT(VARCHAR,M_業態発注分類.発注分類CD),4) 発注分類CD,'(業態)'+発注分類名称,"

'*********************************** upd-start Ver 002 By 鈴木
	xSql2 = ""
	if xSiire <> empty and xSiire<>("NOSELECT") then
		xSql = xSql & " M_発注分類選択.規定値ﾌﾗｸﾞ"
		xSql2 = ",M_発注分類選択.規定値ﾌﾗｸﾞ"
	else
		xSql = xSql & " 0 規定値ﾌﾗｸﾞ"
	end if	
'	if (xBumon = empty or xBumon = "NOSELECT") and (xSiire = empty or xSiire = "NOSELECT") then
'			xSql = xSql & " 0 規定値ﾌﾗｸﾞ"
'	else	
'		if xBumon <> empty and xBumon<>("NOSELECT") and xstrBumonFlg = "0" then
'			xSql = xSql & " M_部門発注分類選択.規定値ﾌﾗｸﾞ"
'			xSql2 = " M_部門発注分類選択.規定値ﾌﾗｸﾞ"
'		else if	xSiire <> empty or xSiire<>("NOSELECT") then
'			xSql = xSql & " M_発注分類選択.規定値ﾌﾗｸﾞ"
'			xSql2 = " M_発注分類選択.規定値ﾌﾗｸﾞ"
'			end if
'		end if	
'	end if
'*********************************** upd-end   Ver 002 By 鈴木
		
	xSql = xSql & " FROM M_業態発注分類 INNER JOIN M_店舗 " 
	xSql = xSql & " ON M_業態発注分類.企業CD=M_店舗.企業CD AND M_業態発注分類.業態CD=M_店舗.業態CD"
		
	if xBumon <> empty and xBumon <> "NOSELECT" then
		xSql = xSql & " INNER JOIN M_部門発注分類選択"
		xSql = xSql & " ON M_業態発注分類.企業CD = M_部門発注分類選択.企業CD"
		xSql = xSql & " AND M_業態発注分類.発注分類CD = M_部門発注分類選択.発注分類CD"
		xSql = xSql & " AND M_店舗.店舗CD=M_部門発注分類選択.店舗CD"
	end if
			
	if xSiire <> empty and xSiire <> "NOSELECT" then
		xSql = xSql & " INNER JOIN M_発注分類選択"
		xSql = xSql & " ON M_業態発注分類.企業CD = M_発注分類選択.企業CD"
		xSql = xSql & " AND M_業態発注分類.発注分類CD = M_発注分類選択.発注分類CD"
		xSql = xSql & " AND M_店舗.店舗CD=M_発注分類選択.店舗CD"
	end if
			
	xSql = xSql & " WHERE  M_業態発注分類.企業CD=" & aplngKigyoCd & " AND M_店舗.店舗CD=" & aplngTenpoCd
		
	if xBumon <> empty and xBumon <> "NOSELECT" then
		xSql = xSql & " AND M_部門発注分類選択.部門CD=" & xBumon
		xSql = xSql & " AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ=0 "
	end if
			
	if xSiire <> empty and xSiire <> "NOSELECT" then
		xSql = xSql & " AND M_発注分類選択.仕入先CD=" & Right(xSiire,8)
		xSql = xSql & " AND M_発注分類選択.業店判断ﾌﾗｸﾞ=0"
	end if

'*********************************** upd-start Ver 002 By 鈴木
	xSql = xSql & " GROUP BY M_業態発注分類.発注分類CD,発注分類名称" & xSql2
'	if (xBumon = empty or xBumon = "NOSELECT") and (xSiire = empty or xSiire = "NOSELECT") then
'		xSql = xSql & " GROUP BY M_業態発注分類.発注分類CD,発注分類名称 "
'	else
'		xSql = xSql & " GROUP BY M_業態発注分類.発注分類CD,発注分類名称, " & xSql2
'	end if
'*********************************** upd-end   Ver 002 By 鈴木

	xSql = xSql & " ORDER BY 発注分類CD"

	select case cfMkArraySearchData(xSql,aplngHattyuCnt,apstrHattyuTbl,false)
	case SQL_DATA_NONE
	'表示データ存在なし
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(default.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf01p")	
		apintError = 99
		exit function
	end select
		
	xIdx = 1
	apstrKitei = ""
	for xIdx = 0 to aplngHattyuCnt-1 step 1
		if apstrHattyuTbl(2,xIdx) = "1" then
			apstrKitei = apstrHattyuTbl(0,xIdx)
			exit for
		end if	
	next
	
	'選択無しのみの場合の発注分類一覧を作製
	apstrHattyuTbl2(0,0) = "NOSELECT"
	apstrHattyuTbl2(1,0) = "選択なし"
	
	'■ 仕入先一覧取得
	xSql =""
	xSql = xSql & "SELECT 仕入先TBL.仕入先CD"
	xSql = xSql & "     , MAX(仕入先TBL.仕入先略称)"
	xSql = xSql & "     , MAX(仕入先TBL.店舗CD) 店舗CD"
	xSql = xSql & "     , MAX(仕入先TBL.優先順位) 優先順位"
	xSql = xSql & "  FROM (SELECT Right('00000000' + Convert(Varchar, M_店舗仕入先選択.仕入先CD), 8) AS 仕入先CD"
	xSql = xSql & "             , M_企業仕入先.仕入先略称"
	xSql = xSql & "             , M_店舗仕入先選択.優先順位"
	xSql = xSql & "             , M_店舗仕入先選択.店舗CD"
	xSql = xSql & "          FROM M_店舗仕入先選択"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               M_企業仕入先"
	xSql = xSql & "            ON M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & "           AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & "         WHERE M_店舗仕入先選択.企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND M_店舗仕入先選択.店舗CD = " & aplngTenpoCd
	xSql = xSql & "           AND M_店舗仕入先選択.取引終了日 >= '" & apstrNouhinDay & "'"
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT 'H' + Right('00000000' + Convert(Varchar, M_店舗.店舗CD), 8) AS 仕入先CD"
	xSql = xSql & "             , '(配送)' + M_店舗.店舗名称 AS 仕入先略称"
	xSql = xSql & "             , 99 AS 優先順位"
	xSql = xSql & "             , M_店舗.店舗CD"
	xSql = xSql & "          FROM (SELECT *"
	xSql = xSql & "                  FROM M_店舗"
	xSql = xSql & "                 WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "                   AND 店舗CD <> " & aplngTenpoCd
	xSql = xSql & "                   AND 店舗区分 = 2"
	xSql = xSql & "               ) AS M_店舗"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_配送店舗設定"
	xSql = xSql & "                 WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "                   AND 店舗CD = " & aplngTenpoCd
	xSql = xSql & "               ) M_配送店舗設定"
	xSql = xSql & "            ON M_店舗.企業CD = M_配送店舗設定.企業CD"
	xSql = xSql & "           AND M_店舗.店舗CD = M_配送店舗設定.配送部門CD"
	xSql = xSql & "         UNION "
	xSql = xSql & "        SELECT 'H' + Right('00000000' + Convert(Varchar, VM_店舗.配送部門CD), 8) AS 仕入先CD"
	xSql = xSql & "             , '(配送)'+WK_配送.店舗名称 AS 仕入先略称"
	xSql = xSql & "             , 99 AS 優先順位"
	xSql = xSql & "             , VM_店舗.店舗CD"
	xSql = xSql & "          FROM (SELECT 企業CD"
	xSql = xSql & "                     , 店舗CD"
	xSql = xSql & "                     , 配送部門CD"
	xSql = xSql & "                  FROM VM_企業店舗食材"
	xSql = xSql & "                 WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "                   AND 配送部門CD <> 0"
	xSql = xSql & "                   AND 店舗CD = " & aplngTenpoCd
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       企業CD"
	xSql = xSql & "                     , 店舗CD"
	xSql = xSql & "                     , 配送部門CD"
	xSql = xSql & "               ) VM_店舗"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_店舗"
	xSql = xSql & "                 WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "                   AND 店舗区分 = 2"
	xSql = xSql & "               ) WK_配送"
	xSql = xSql & "            ON VM_店舗.企業CD = WK_配送.企業CD"
	xSql = xSql & "           AND VM_店舗.配送部門CD = WK_配送.店舗CD"
	xSql = xSql & "         WHERE VM_店舗.配送部門CD <> VM_店舗.店舗CD"
	xSql = xSql & "           AND IsNull(WK_配送.企業CD, 0) <> 0"
	xSql = xSql & "       ) 仕入先TBL"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       仕入先TBL.仕入先CD"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       優先順位"
	xSql = xSql & "     , 店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aglngShiireCnt,apstrShiireTbl, False)
		Case SQL_DATA_NONE
			'表示データ存在なし	
			apintError = 1
			Exit Function
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "asGetData(default.asp):" & err.Description & "【SQL】" & xSql, "Error","ghf01p")	
			apintError = 99
			Exit Function
	End Select

	'正常終了
	afGetData = True
End Function	
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 

'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/05/12 Rev 8.5.12 新規作成  by himehara
'************************************************************************
	Dim xstrMsg			'ﾒｯｾｰｼﾞ
	Dim xstrFontSize	'フォントサイズ
	Dim xstrStyleSheet	'スタイルシート

	'エラーメッセージ設定
	Select Case apintMsgCd
		Case 0
			xstrMsg = "表示できるデータがありません<br>(管理者に問い合わせてください)"
		Case 1
			xstrMsg = "仕入先マスタ関連に必要なデータが<br>存在しませんでした"
		Case 99
			xstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	End Select
	
	'フォントサイズ・スタイルシート設定
	If Trim(Session("KaizoudoFlg"))="0" Then
		xstrFontSize   = "12px"
		xstrStyleSheet = PDA_MENU_S_STYLESHEET
	Else
		xstrFontSize = "20px"
		xstrStyleSheet = PDA_MENU_B_STYLESHEET
	End If
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=xstrStyleSheet%>">
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
			<font color = "red" style = "font-size:<%=xstrFontSize%>"><strong><%=xstrMsg%></strong></font>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
				<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
			</form>
		</center>
	</td>
</tr>
</table>
</body>
</html>
<% 
End sub
%>





