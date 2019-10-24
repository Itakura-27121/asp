<%@ Language = VBScript %><% Option Explicit %>
<!--#include FILE="../../common/include.asp"-->
<!--#include FILE="../../../../food/common/putlog.asp"-->
<!--#include FILE="../../../../food/common/haisocommon.asp"-->
<!--#include FILE="../../../../food/common/dispstatus.asp"-->

<%
'************************************************************************
'	機能		: PDA発注入力
'	更新履歴	: 2008/05/17 Rev 8.5.23 新規作成 by 安倍
'               : 2009/10/20 Rev 9.10.20 『発注想定日』を『納品日』に変更 by 鈴木
'************************************************************************
%>
<!-- Rev 9.10.20 -->
<%
	Dim agstrStyleSheet				' 利用するスタイルシート
	Dim agstrBtmPosition			' divBtn用top位置指定

	Dim aglngScreenPhase			' 処理遷移(0:発注条件指定からの遷移時[発注入力]
									'          1:発注条件指定からの遷移時[発注済検索]
									'          2:ページ遷移時
									'          3:食材検索時
									'          4:更新処理時
									'          99:エラー処理時?)
	Dim agstrWkID					' セッションID
	Dim agstrWkTime					' ワーク作成日時
	Dim aglngKigyoCd				' 企業CD
	Dim aglngTenpoCd				' 店舗CD
	Dim aglngBumonCd				' 部門CD (0:部門なし)
	Dim aglngKamokuCd				' 科目CD (0:科目指定無し)
'*********************************** upd-start Rev 9.10.20 By 鈴木 『発注想定日』を『納品日』に変更
	Dim agstrNouhinDate				' 納品日
'	Dim agstrHattyuDate				' 発注想定日
'*********************************** upd-end   Rev 9.10.20 By 鈴木
	Dim aglngHyojiKensu				' 表示件数
	Dim agstrHattyuBunruiCd			' 発注分類CD (0:選択なし、業態発注分類の場合は先頭に'G'を付加)
	Dim agstrShiiresakiCd			' 仕入先CD (0:仕入先選択なし、配送部門の場合は先頭に'H'を付加))
	Dim aglngDaibunruiCd			' 大分類CD (0:大分類選択なし)
	Dim agstrDateTime				' 検索実行日時(WK作成日時
	Dim aglngZumiKensaku			' 発注済検索フラグ(1:発注済検索)
	Dim agstrSyokuzaiCd				' 検索食材コード

	Dim agstrHyojiTbl()				' 表示用内容配列
	Dim agstrHyojiResult			' 改頁判断フラグ
	Dim aglngPageCount				' 表示内
	Dim aglngPageNumber				' 現在表示中ページ番号
	Dim aglngPageHoukou				' ページ方向
	Dim aglngSelPage				' セレクトボックス選択ﾍﾟｰｼﾞ番号
	Dim aglngRowNumber				' (食材検索時)検索対象全体での位置行
	Dim aglngPageRowNumber			' (食材検索時)ページ内での表示位置行

	Dim agstrChkTime				' 他ユーザ更新チェック用日時
	Dim agResWKTime					' 操作監視履歴登録用日時
	Dim agstrSearchErrorMsg			' 検索結果食材が見つからなかった場合のメッセージ

	Dim agstrKirikaeTime			' 発注日切替日時 (共通関数内で使用するため定義)
	Dim agintError					' 共通関数で利用しているエラー変数
	Dim aglngChikuCd				' 共通関数で利用している地区コード
	Dim aglngUserCd					' 共通関数で利用しているユーザID
	Dim agErrCnt					' 共通関数で利用しているエラー変数

	' 定数定義
	' 処理遷移指定
	Const P_SCREEN_PHASE_NORMAL   = 0		' 発注条件指定からの遷移
	Const P_SCREEN_PHASE_INPUT    = 1		' 発注条件指定からの遷移[発注済検索]
	Const P_SCREEN_PHASE_MOVEPAGE = 2		' ページ遷移
	Const P_SCREEN_PHASE_SEARCH   = 3		' 食材検索
	Const P_SCREEN_PHASE_UPDATE   = 4		' 更新処理
	Const P_SCREEN_PHASE_ERROR    = 99		' エラー時
	' エラー処理
	Const P_ERR_UPD_SUCCESS       = 1	' 発注データ更新完了
	Const P_ERR_UPD_FAILED        = 2	' 発注データ更新失敗
	Const P_ERR_UPD_NONE          = 3	' 更新対象無し
	Const P_ERR_UPD_ANOTHER       = 4	' 他ユーザ更新あり
	Const P_ERR_SHUTDOWN          = 5	' 締済み
	Const P_ERR_SEARCH_NONE       = 6	' 検索データ無し
	Const P_ERR_PAST_HATTYUDAY    = 7	' 発注日を過ぎた
	Const P_ERR_NOTHING_TENPO     = 98	' 店舗マスタ登録無し
	Const P_ERR_ELSE              = 99	' その他エラー

	' 画面情報からスタイルシートを決定
	If CStr(Trim(Session("KaizoudoFlg"))) = "0" Then
		agstrStyleSheet = PDA_GHF_S_STYLESHEET
		agstrBtmPosition = "80px"
	Else
		agstrStyleSheet = PDA_GHF_B_STYLESHEET
		agstrBtmPosition = "150px"
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<link rel="StyleSheet" type="text/css" href="<%=agstrStyleSheet%>">
<title>発注入力</title>
</head>
<%
	Session("PROCID") = "GHF02P"
	
	'メイン処理
	Call asMain

	Call cfCloseDatabase()
%>

<%
Sub asMain
	Dim xSql

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
''	Call csCheckUseFunction("GHF02P")

	Call asSetArgument
	
	Call csSetPGSTATUS_H()
	
	'DB接続
	If cfConnectDatabase = False Then
		'エラー
		Call csOutputLogTxt(Err.Number, "asMain(default.asp) : " & Err.Description, "Error", "ghf02p")
		agintError = P_ERR_ELSE
		Call asDisplayMsg
		Exit Sub
	End If

'*********************************** upd-start Rev 9.10.20 By 鈴木 『発注想定日』を『納品日』に変更
	'発注日を設定(共通関数用で使用)
	If afGetHacchuDay() = False Then
		agintError = P_ERR_ELSE
		Call asDisplayMsg
		Exit Sub
	End If
'	' 発注想定日が現在日より過去の日付で無いことを確認
'	If afCheckHattyuDay(agstrHattyuDate) = False Then
'		' 発注想定日を過ぎている
'		agintError = P_ERR_PAST_HATTYUDAY
'		Call asDisplayMsg
'		Exit Sub
'	End If
'*********************************** upd-end   Rev 9.10.20 By 鈴木

	Select Case CLng(aglngScreenPhase)
		Case P_SCREEN_PHASE_NORMAL, P_SCREEN_PHASE_INPUT

			Call csSetPGSTATUS_Bar(1)
			'操作監視履歴登録
			agResWKTime = Format(now, "yyyy/mm/dd") & " " & Format(now, "hh:nn:ss")
			Call cfSrchWriteLog(false, agResWKTime)

			Call csSetPGSTATUS_Bar(1)
			' 使用可能食材検索
			Select Case afGetSyokuzaiData
				Case SQL_SUCCESS
				Case SQL_DATA_NONE
					' 対象データ無しエラー表示
					agintError = P_ERR_SEARCH_NONE
					Call asDisplayMsg
					Exit Sub
				Case Else
					' 異常発生エラー
					Call csOutputLogTxt(Err.Number, "asMain(default.asp)：" & Err.Description, "Error", "ghf02p")
					agintError = P_ERR_ELSE
					Call asDisplayMsg
					Exit Sub
			End Select

			Call csSetPGSTATUS_Bar(1)

			Dim xChikuCd
			Dim xShiiresakiCd
			Dim xHaisoKbn
			Const P_KBN_SHIIRESAKI = 0
			Const P_KBN_HAISO = 1

			' 処理対象店舗の地区コードを取得
			xSql = "select 地区CD from M_店舗 where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
			Select Case cfGetSearchData(xSql, xChikuCd, false)
				Case SQL_DATA_NONE, SQL_NG
					Call csOutputLogTxt(Err.Number, "afCheckHattyuDay(default.asp) : " & Err.Description & "【SQL】" & xSQL, "Error", "ghf02p")
					agintError = P_ERR_NOTHING_TENPO
					Call asDisplayMsg
					Exit Sub
			End Select

			xShiiresakiCd = CLng(Right(agstrShiiresakiCd, 8))
			If Left(CStr(agstrShiiresakiCd), 1) = "H" Then
				xHaisoKbn = P_KBN_HAISO
			Else
				xHaisoKbn = P_KBN_SHIIRESAKI
			End If

			Call csSetPGSTATUS_Bar(1)

'*********************************** upd-start Rev 9.10.20 By 鈴木 『発注想定日』を『納品日』に変更
			If Not(afChkDayHaiso(agstrWkID, agstrWkTime, aglngKigyoCd, aglngTenpoCd _
					, aglngBumonCd, xChikuCd, xShiiresakiCd, xHaisoKbn, agstrNouhinDate, "", "")) Then
				Call csOutputLogTxt(Err.Number, "asMain(default.asp)：" & Err.Description, "Error", "ghf02p")
				' agintErrorは関数内でセットしている
				Call asKoushinHTML(agintError, "")
				Exit Sub
			End if
'			' afGetNearDayHaiso()内で使用しているので発注日をセット
'			agstrVirtualDay = agstrHattyuDate
'			' 指定発注日の直近納品日の発注予定仕入先を取得して
'			' ワークテーブルに登録まで実施
'			If Not(afGetNearDayHaiso(agstrWkID, agstrWkTime, aglngKigyoCd, aglngTenpoCd _
'					, aglngBumonCd, xChikuCd, xShiiresakiCd, xHaisoKbn, agstrHattyuDate)) Then
'				Call csOutputLogTxt(Err.Number, "asMain(default.asp)：" & Err.Description, "Error", "ghf02p")
'				' agintErrorは関数内でセットしている
'				Call asKoushinHTML(agintError, "")
'				Exit Sub
'			End if
'*********************************** upd-end   Rev 9.10.20 By 鈴木

			' 既に発注数が設定されているものがあれば数量を設定
			If Not afUpdWorkForHattyu Then
				Call csOutputLogTxt(Err.Number, "asMain(default.asp)：" & Err.Description, "Error", "ghf02p")
				' agintErrorは関数内でセットしている
				Call asDisplayMsg
				Exit Sub
			End If

			Call cfSrchWriteEndLog(false, agResWKTime)
		Case P_SCREEN_PHASE_MOVEPAGE
			' ワークテーブルを移動前のページの内容で更新
			If afWkKoushin = False Then
				' agintErrorは関数内でセットしている
				Call asDisplayMsg
				Exit Sub
			End If

		Case P_SCREEN_PHASE_SEARCH
			' ワークテーブルを移動前のページの内容で更新
			If afWkKoushin = False Then
				' agintErrorは関数内でセットしている
				Call asDisplayMsg
				Exit Sub
			End If

			' 指定された食材を検索して使用可能である場合は表示対象にする
			If afUpdWorkForHattyu = False Then
				' agintErrorは関数内でセットしている
				Call asDisplayMsg
				Exit Sub
			Else
				' 検索結果がヒットしていない場合は取得処理は行わない
				If agstrSearchErrorMsg = "" Then
					' 使用可能食材の表示されるページ番号と表示順番を取得
					If afGetAddSyokuzaiDispPages = False Then
						' agintErrorは関数内でセットしている
						Call asDisplayMsg
						Exit Sub
					End If
				Else
					' ページ遷移を制御
					aglngPageHoukou = 1
					aglngPageNumber = aglngPageNumber - aglngHyojiKensu
					aglngSelPage = aglngPageNumber
				End If
			End If

		Case P_SCREEN_PHASE_UPDATE
			' ワークテーブルを移動前のページの内容で更新
			If afWkKoushin = False Then
				' agintErrorは関数内でセットしている
				Call asDisplayMsg
				Exit Sub
			End If

			' 更新処理を実施
			If afUpdData() = False Then
				' エラー画面表示は関数内でasKoushinHTML()を呼び出して実施
				Exit Sub
			End If

			If CInt(agErrCnt) = 0 Then
				' 更新処理正常終了
				Call asKoushinHTML(2, "")
				Exit Sub
			Else
				' 一部更新失敗あり
				Call asTimeoutHTML(1)
			End If

			Call csSetPGSTATUS_F()
			Call csClsPGSTATUS()

			Exit Sub
		Case Else
			' ここへはこないはずです
			Call csOutputLogTxt(Err.Number, "asMain(default.asp) : " & Err.Description & "[" & aglngScreenPhase & "]", "Error", "ghf02p")
			agintError = P_ERR_ELSE
			Call asDisplayMsg
			Exit Sub
	End Select

	' 表示データを取得
	If afGetDataTbl() = False Then
		Call asKoushinHTML(agintError, "")
		Exit Sub
	Else
		If CLng(agintError) <> 0 Then
			Call asKoushinHTML(agintError, "")
			Exit Sub
		End If
	End If

	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	' 画面作成
	Call asEditHTML

	Exit Sub
End Sub
%>

<%

'************************************************************************
'	画面描画
'************************************************************************
Sub asEditHTML
%>
<script language="JavaScript">
<!--//
	history.forward();
<%	Call csFuncChkSQL() %>

	/* 移動ボタンクリック */
	function ajMovePage(apMode) {
		frmMeisai.hidPhaseMine.value = <%=P_SCREEN_PHASE_MOVEPAGE%>
		frmMeisai.hidPageHoukou.value = apMode;

		if(apMode == 2) {
			// 「前へ」なので現在ページ番号をデクリメント
			frmMeisai.hidSelPage.value--;
		} else {
			// 「次へ」なので現在ページ番号をインクリメント
			frmMeisai.hidSelPage.value++;
		}

		frmMeisai.submit();
	}
	/* ページセレクト変更 */
	function ajSelPage(apPageNumber) {
		frmMeisai.hidPhaseMine.value = <%=P_SCREEN_PHASE_MOVEPAGE%>;
		frmMeisai.hidPageHoukou.value = 1;
		frmMeisai.hidPageNumber.value= <%=aglngHyojiKensu%> * (apPageNumber - 2);
		// 現在選択ﾍﾟｰｼﾞ番号を保持
		frmMeisai.hidSelPage.value = frmMeisai.selPage.value;
		frmMeisai.submit();
	}
	/* 更新ボタンクリック */
	function ajUpdate() {
		frmMeisai.hidPhaseMine.value = <%=P_SCREEN_PHASE_UPDATE%>
		frmMeisai.submit();
	}
	/* 検索ボタンクリック */
	function ajSearch() {
		if(frmMeisai.txtinSyokuzaiCd.value == "") {
			alert("食材コードを入力してください");
			return false;
		}
		// 不正文字は削除
		csFuncChkSQL(frmMeisai.txtinSyokuzaiCd);
		
		frmMeisai.hidPhaseMine.value = <%=P_SCREEN_PHASE_SEARCH%>
		frmMeisai.submit();
	}
	/* 戻るボタンクリック */
	function ajBack() {
		if(confirm("発注入力を終了してよろしいですか？") == false) {
			return false;
		}
		frmMeisai.action = "../ghf01p/default.asp"
		frmMeisai.submit();
	}
	/* 食材コード入力テキストボックスでのkeydown時処理 */
	function ajKeyDownBySyokuzaiCd(apKeyCode) {
		if(apKeyCode == 13) {
			// エンターキー(?)が入力された場合
			// OKボタンや登録ボタンでもここか？
			return ajSearch();
		}
	}
	/* 発注量テキストボックスにフォーカスを設定 */
	function ajSetFocus() {
		// 基本は食材コードテキストボックスにフォーカス
		frmMeisai.txtinSyokuzaiCd.focus();
<%	If CLng(aglngScreenPhase) = P_SCREEN_PHASE_SEARCH Then	%>
<%		If CStr(agstrSearchErrorMsg) <> "" Then	%>
<%			' 検索結果が見つからなかった場合は食材コードテキストボックスにフォーカス %>
			frmMeisai.txtinSyokuzaiCd.focus();
<%		Else	%>
<%		Dim xCnt %>
<%		For xCnt = 0 To UBound(agstrHyojiTbl, 2) %>
<%			' 検索食材CDと一致する食材の発注数量にフォーカス %>
<%			If CStr(agstrSyokuzaiCd) = CStr(agstrHyojiTbl(9, xCnt)) Then %>
				frmMeisai.txtinSuryo<%=xCnt%>.focus();
<%			End If %>
<%		Next %>
<%		End If %>
<%	End If %>
	}
-->
</script>
	<body topmargin="2px" bottommargin="2px" leftmargin="2px" rightmargin="2px" onload="ajSetFocus();">
	<div id="divTop" style="position:fixed; width:100%; height:95%; z-index:1; top:0px;">
		<table width="100%" height="8%" align="center" valign="top" border="0" cellspacing="0" cellpadding="0">
		<form name="frmMeisai" method="POST" action="" target="">
			<tr>
<%	' 移動ボタンのdisable制御
	Dim xPrevBtn
	Dim xNextBtn
	xPrevBtn = "disabled"
	xNextBtn = "disabled"
	Select Case agstrHyojiResult
		Case BUTTON_NEXT
			xNextBtn = ""
		Case BUTTON_BACK
			xPrevBtn = ""
		Case BUTTON_BOTH
			xPrevBtn = ""
			xNextBtn = ""
	End Select
%>
				<td width="15%"><input type="button" class="input_button" name="btnPrev" value="前へ" <%=xPrevBtn%>
					onclick="if(ajCheckUpdateWork()){ajMovePage(2);}"></td>
				<td width="15%"><input type="button" class="input_button" name="btnNext" value="次へ" <%=xNextBtn%>
					onclick="if(ajCheckUpdateWork()){ajMovePage(1);}"></td>
				<td width="40%" align="center">
					<select name="selPage" width="90%"
						onchange="if(ajCheckUpdateWork()){
									frmMeisai.hidSelPage.value=this.value;ajSelPage(this.value);
								}else{
									frmMeisai.selPage.value=frmMeisai.hidSelPage.value;
								}">
<%
				Dim xIdx
				For xIdx = 1 To (CLng(aglngPageCount) + CLng(aglngHyojiKensu) -1) \ CLng(aglngHyojiKensu)
					If xIdx = CLng(aglngPageNumber) / CLng(aglngHyojiKensu) + 1 Then
%>						<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%					Else %>
						<option value="<%=xIdx%>"><%=xIdx%></option>
<%
					End If
				Next
%>
					</select>
					<input type="hidden" name="hidSelPage" value="<%=aglngSelPage%>">
				</td>
				<input type="hidden" name="hidPageHoukou" value="<%=aglngPageHoukou%>">
				<td width="15%"><input type="button" class="input_button" name="btnUpdate" value="更新" style="color: red" onclick="if(ajCheckUpdateWork()){ajUpdate();}"></td>
				<td width="15%"><input type="button" class="input_button" name="btnBack" value="戻る" onclick="ajBack()"></td>
			</tr>
		</table>
		<table width="100%" height="8%" align="center"
			border="1" cellspacing="0" cellpadding="0" background="">
			<tr>
				<td nowrap width="*" bgcolor="<%= ORDER_TABLE_TITLE%>"><font color="white">食材コード</font></td>
				<td width="65%">
					<input type="text" class="input_text" name="txtinSyokuzaiCd" style="width:100%; text-align:left; ime-mode:disabled;"
						maxlength=13 onkeydown="ajKeyDownBySyokuzaiCd(event.keyCode);">
				</td>
				<td width="15%" align="center">
					<input type="button" class="input_button" name="btnSearch" value="検索" onclick="if(ajCheckUpdateWork()){ajSearch();}">
				</td>
			</tr>
		</table>
		<table width="100%" height="10%" align="center"
			border="1" cellspacing="0" cellpadding="0" background="">
			<tr bgcolor="<%= ORDER_TABLE_HATTYUCOLOR %>">
				<td width="100%" align="left" colspan="3">食材【規格】</td>
			</tr>
			<tr bgcolor="<%= ORDER_TABLE_HATTYUCOLORDARK %>">
				<td nowrap width="35%" align="center">発注済数量</td>
				<td nowrap width="35%" align="center">発注数量</td>
				<td nowrap width="30%" align="center">発注単位</td>
			<tr>
		</table>
	</div>
	<div id="divBtm" style="position:absolute; width:100%; height:50%; z-index:2; top:<%=agstrBtmPosition%>;">
<%	If CLng(aglngScreenPhase) = P_SCREEN_PHASE_SEARCH And CStr(agstrSearchErrorMsg) <> "" Then %>
<%		' 食材検索時でかつ検索結果が見つからなかった場合 %>
			<center><font color="red"><strong><%=agstrSearchErrorMsg%></strong></font></center>
<%	End If %>

		<table width="100%" height="10%" align="center" valign="top"
			border="1" cellspacing="0" cellpadding="0" background="">

<%	Dim xRow %>
<%	If CLng(aglngZumiKensaku) = P_SCREEN_PHASE_INPUT And CLng(agstrHyojiResult) = SQL_DATA_NONE  Then %>
<%		' 発注済検索時で表示結果無しの場合 %>
<%	Else %>
<%
	For xRow = 0 To UBound(agstrHyojiTbl, 2)
		If CStr(agstrHyojiTbl(3, xRow)) = "0" Then
			' 発注済量が0なので空白表示
			agstrHyojiTbl(3, xRow) = "　"
		End If
		If CStr(agstrHyojiTbl(4, xRow)) = "0" Then
			' 発注量が0なので空白表示
			agstrHyojiTbl(4, xRow) = ""
		End If
%>
			<tr bgcolor="<%= ORDER_TABLE_HATTYUCOLOR %>">
<%			If IsNull(agstrHyojiTbl(1, xRow)) Or Trim(CStr(agstrHyojiTbl(1, xRow))) = "" Then %>
				<td width="100%" align="left" colspan="3"><%=agstrHyojiTbl(0, xRow)%></td>
<%			Else	%>
				<td width="100%" align="left" colspan="3"><%=agstrHyojiTbl(0, xRow)%>【<%=agstrHyojiTbl(1, xRow)%>】</td>
<%			End If %>
			</tr>
			<tr bgcolor="<%= ORDER_TABLE_HATTYUCOLORDARK %>">
				<td width="35%" align="right"><%=agstrHyojiTbl(3, xRow)%></td>
				<td width="35%" align="center">
					<input type="text" class="input_text" name="txtinSuryo<%=xRow%>"
						style="width:85%; text-align:right; ime-mode:disabled"
						onkeydown="if(event.keyCode==17){frmMeisai.txtinSyokuzaiCd.focus();}"
						maxlength=9 value="<%=agstrHyojiTbl(4, xRow)%>">
				</td>
				<td width="*" align="center"><%=agstrHyojiTbl(5, xRow)%></td>
			<tr>
			<input type="hidden" name="hidSyokuzaiCd<%=xRow%>" value="<%=agstrHyojiTbl(9, xRow)%>">
			<input type="hidden" name="hidIrisu<%=xRow%>" value="<%=agstrHyojiTbl(2, xRow)%>">
			<input type="hidden" name="hidNouhinbi<%=xRow%>" value="<%=agstrHyojiTbl(6, xRow)%>">
			<input type="hidden" name="hidTanka<%=xRow%>" value="<%=agstrHyojiTbl(7, xRow)%>">
			<input type="hidden" name="hidKingaku<%=xRow%>" value="<%=agstrHyojiTbl(8, xRow)%>">
			<input type="hidden" name="hidHattyuZumiSuryo<%=xRow%>" value="<%=agstrHyojiTbl(3, xRow)%>">
<%
	Next
%>
<%	End If	%>
		</table>
		</div>
			<input type="hidden" name="hidScreenPhase" value="<%=aglngScreenPhase%>">
			<input type="hidden" name="hidPhaseMine" value="<%=aglngScreenPhase%>">
			<input type="hidden" name="hidSessionId" value="<%=agstrWkID%>">
			<input type="hidden" name="hidWkTime" value="<%=agstrWkTime%>">
			<input type="hidden" name="hidChkTime" value="<%=agstrChkTime%>">
			<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
			<input type="hidden" name="hidTenpoCd" value="<%=aglngTenpoCd%>">
			<input type="hidden" name="hidBumonCd" value="<%=aglngBumonCd%>">
			<input type="hidden" name="hidKamokuCd" value="<%=aglngKamokuCd%>">
			<input type="hidden" name="hidNouhinDate" value="<%=agstrNouhinDate%>">
			<input type="hidden" name="hidHyojiKensu" value="<%=aglngHyojiKensu%>">
			<input type="hidden" name="hidHattyuBunruiCd" value="<%=agstrHattyuBunruiCd%>">
			<input type="hidden" name="hidShiiresakiCd" value="<%=agstrShiiresakiCd%>">
			<input type="hidden" name="hidDaibunruiCd" value="<%=aglngDaibunruiCd%>">
			<input type="hidden" name="hidZumiKensaku" value="<%=aglngZumiKensaku%>">
			<input type="hidden" name="hidPageNumber" value="<%=aglngPageNumber%>">
			<input type="hidden" name="hidPageCount" value="<%=aglngPageCount%>">
			<input type="hidden" name="hidDataCount" value="<%=xRow%>">
		</form>
	</body>
</html>
<script language="JavaScript">
<!--//
	// ワークテーブル更新前チェック処理
	function ajCheckUpdateWork() {
		var xIdx;
		var xIrisu;
		var xTanka;
		var xSuryo;
		var xZumiSuryo;
		var xKingaku;

<%	If xRow > 0 Then %>
		for(xIdx = 0 ; xIdx < <%=xRow%> ; xIdx++) {
<%			csIsNumeric2 "frmMeisai.elements['txtinSuryo'+xIdx]", "7", "1" %>
			// マイナス値は不可
			if(frmMeisai.elements['txtinSuryo'+xIdx].value < 0) {
				alert("発注量はマイナス入力できません");
				frmMeisai.elements['txtinSuryo'+xIdx].focus();
				return false;
			}
			// 金額チェック
			xSuryo     = frmMeisai.elements['txtinSuryo'+xIdx].value;
			xZumiSuryo = frmMeisai.elements['hidHattyuZumiSuryo'+xIdx].value;
			xIrisu     = frmMeisai.elements['hidIrisu'+xIdx].value;
			xTanka     = frmMeisai.elements['hidTanka'+xIdx].value;

			xKingaku = csRoundNumber((xSuryo * xIrisu * xTanka) + (xZumiSuryo * xIrisu * xTanka), 1, 1)
			if(xKingaku > 9999999) {
				alert("金額桁数が制限を超えています");
				frmMeisai.elements['txtinSuryo'+xIdx].focus();
				return false;
			}
		}
<%	End If %>

		return true;
	}
//-->
</script>
<%	Call csRoundNumber %>
<%
End Sub
%>
<%
'*********************************** del-start Rev 9.10.20 By 鈴木 『発注想定日』を『納品日』に変更
'Function afCheckHattyuDay(xHattyuDate)
''************************************************************************
''	発注想定日が現在日付を過ぎているか調べる
''	引数		：発注想定日
''	戻り値		：True:過ぎていない False:過ぎている
''	更新履歴	：2008/05/18 Rev 5.8.18 新規作成 by 安倍
''************************************************************************
'	Dim xNow
'	Dim xSQL
'	Dim xKirikaeTime
'
'	afCheckHattyuDay = False
'
'	' 発注日切替時間を取得
'	xSQL = "select 発注日切替時間 from M_ｺﾝﾄﾛｰﾙ where ID = 1 "
'	Select Case cfGetSearchData(xSQL, xKirikaeTime, false)
'		Case SQL_DATA_NONE, SQL_NG
'			Call csOutputLogTxt(Err.Number, "afCheckHattyuDay(default.asp) : " & Err.Description & "【SQL】" & xSQL, "Error", "ghf02p")
'			Exit Function
'		Case SQL_SUCCESS
'			' 共通関数内で使用しているので設定
'			agstrKirikaeTime = CStr(xKirikaeTime)
'	End Select
'
'	' 現在日時の日付を算出
'	xNow = cfSetDatetime()
'	If CStr(xKirikaeTime) > CStr(left(right(xNow, 8), 5)) Then
'		' 切替時間を過ぎていないので前日
'		xNow = left(DateAdd("d", -1, xNow), 10)
'	Else
'		xNow = left(xNow, 10)
'	End If
'	' 共通関数内で使用しているので設定
'	agstrToday = CStr(xNow)
'
'	' 発注想定日と比較
'	If CStr(xNow) > CStr(xHattyuDate) Then
'		afCheckHattyuDay = False
'		' 発注可能日を過ぎている！！
'		Exit Function
'	End If
'
'''	' 発注想定日を切替前の日付にしておく
'''	xHattyuDate = xNow
'	afCheckHattyuDay = True
'	Exit Function
'End Function
'*********************************** del-end   Rev 9.10.20 By 鈴木
%>

<%
'*********************************** add-start Rev 9.10.20 By 鈴木 『発注想定日』を『納品日』に変更
Function afGetHacchuDay()
'************************************************************************
'*  関数名　　: afGetHacchuDay() 
'*  版数　　　: 001
'*  機能概要　: 入力発注日の取得(本日度)
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/02/08 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp

	afGetHacchuDay = false
	
	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE,SQL_NG
	'エラー
		Call csOutputLogtxt("afGetHacchuDay(meisaicommon.asp)", Err.Description & "【SQL】" & xSql, "Error", "ghf170")
		agintError = 99
		exit function
	case SQL_SUCCESS
		agstrKirikaeTime = cstr(xTemp)
	end select
	
	'現在日設定
	agstrToday = cfSetDatetime()
	if cstr(agstrKirikaeTime) >= cstr(mid(agstrToday,12,5)) then
	'システム日付－1
		agstrToday = left(dateadd("d",-1,agstrToday),10)
	else
	'システム日付
		agstrToday = left(agstrToday,10)
	end if
	
	afGetHacchuDay = true
	
End Function
'*********************************** add-end   Rev 9.10.20 By 鈴木
%>

<%
function afGetSyokuzaiData()
'************************************************************************
'*  関数名　　: afGetSyokuzaiData() 
'*  機能概要　: 食材データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2008/05/18 Rev 8.5.23 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xTemp

	On Error Resume Next
	afGetSyokuzaiData = SQL_NG

	xSql = "SELECT TBL食材.企業食材CD,TBL食材.企業食材名称,TBL食材.大分類CD,M_大分類.大分類名称,TBL食材.中分類CD"
	xSql = xSql & ",CASE WHEN TBL食材.配送部門CD=" & aglngTenpoCd & " THEN 0 ELSE TBL食材.配送部門CD END,IsNull(M_配送.配送名称,'')"
	If CStr(agstrHattyuBunruiCd) <> "0" Then
		xSql = xSql & ",0,WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	Else
		xSql = xSql & ",0,0"
	End If
	xSql = xSql & ",CASE WHEN CASE WHEN TBL食材.配送部門CD=" & aglngTenpoCd & " THEN 0 ELSE TBL食材.配送部門CD END = 0 THEN 配送ﾊﾟﾀｰﾝCD ELSE 本部配送ﾊﾟﾀｰﾝCD END"
	xSql = xSql & ",TBL食材.新仕入先開始日"
	'旧仕入先情報
	xSql = xSql & ",IsNull(convert(varchar,TBL食材.仕入先CD),'999999999'),TBL食材.規格,TBL食材.発注入数,M_単位_発注.単位名称,M_単位.単位名称"
	xSql = xSql & ",IsNull(TBL食材.取扱開始日,'0000/00/00'),IsNull(TBL食材.取扱終了日,'9999/99/99')"
	xSql = xSql & ",IsNull(TBL食材.新単価開始日,'9999/99/99'),TBL食材.本部旧売価,TBL食材.本部新売価,TBL食材.店舗旧売価,TBL食材.店舗新売価"
	'新仕入先情報
	xSql = xSql & ",TBL食材.新仕入先CD,TBL食材.新規格,TBL食材.新発注入数,M_単位_発注新.単位名称,M_単位新.単位名称"
	xSql = xSql & ",TBL食材.新取扱開始日,TBL食材.新取扱終了日"
	xSql = xSql & ",TBL食材.新新単価開始日,TBL食材.新本部旧売価,TBL食材.新本部新売価,TBL食材.新店舗旧売価,TBL食材.新店舗新売価"
	'振替情報情報
	xSql = xSql & ",TBL食材.本部入数,M_単位_本部.単位名称,M_単価単位_本部.単位名称"
	xSql = xSql & ",TBL食材.新振替単価開始日,TBL食材.振替単価,TBL食材.振替単価適用区分"
	xSql = xSql & ",TBL食材.新振替単価,TBL食材.新振替単価適用区分"
	'半製品情報
	xSql = xSql & ",TBL食材.半製品区分,TBL食材.半製品原価"
	'科目CD
	xSql = xSql & ",M_大分類.科目CD"

	xSql = xSql & ",CASE WHEN CASE WHEN TBL食材.配送部門CD=" & aglngTenpoCd & " THEN 0 ELSE TBL食材.配送部門CD END = 0 THEN 新配送ﾊﾟﾀｰﾝCD ELSE 本部配送ﾊﾟﾀｰﾝCD END"
	xSql = xSql & " FROM ((((("
	xSql = xSql & " (SELECT * FROM VM_企業店舗食材 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd & " "
	If aglngDaibunruiCd <> "0" Then
		'条件に大分類CDを追加
		xSql = xSql & " AND 大分類CD = " & aglngDaibunruiCd & " "
	End If
	'条件に食材を追加
	xSql = xSql & " ) AS TBL食材 "

	If CStr(agstrHattyuBunruiCd) <> "0" Then
		If Left(agstrHattyuBunruiCd, 1) = "1" then
			'業態発注分類
			xSql = xSql & " INNER JOIN (SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.* ,店舗.店舗CD FROM (SELECT * FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd
			xSql = xSql & " AND 店舗CD = " & aglngTenpoCd & ") AS 店舗 "
			xSql = xSql & "		 LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = 店舗.企業CD "
			xSql = xSql & "			   AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = 店舗.業態CD"
			xSql = xSql & "			   AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD =" & CLng(Right(agstrHattyuBunruiCd, 4)) & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "  ON TBL食材.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql = xSql & " AND TBL食材.店舗CD = WK_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
			xSql = xSql & " AND TBL食材.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
		Else
			'発注分類(店舗)
			xSql = xSql & " INNER JOIN (SELECT * FROM M_ｵｰﾀﾞﾌﾞｯｸ WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
			xSql = xSql & " AND 発注分類CD = " & CLng(Right(agstrHattyuBunruiCd, 8)) & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "  ON TBL食材.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xSql = xSql & " AND TBL食材.店舗CD = WK_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
			xSql = xSql & " AND TBL食材.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
		End If
	End If

	xSql = xSql & " LEFT JOIN M_大分類 ON TBL食材.大分類CD = M_大分類.大分類CD "
	xSql = xSql & " AND TBL食材.企業CD = M_大分類.企業CD "
	xSql = xSql & " AND TBL食材.大分類CD = M_大分類.大分類CD) "
	xSql = xSql & " LEFT JOIN M_単位 ON M_単位.単位CD = TBL食材.単価単位) "
	xSql = xSql & " LEFT JOIN M_単位 AS M_単位新 ON M_単位新.単位CD = TBL食材.新単価単位) "
	xSql = xSql & " LEFT JOIN M_単位 AS M_単位_発注 ON M_単位_発注.単位CD = TBL食材.発注単位) "
	xSql = xSql & " LEFT JOIN M_単位 AS M_単位_発注新 ON M_単位_発注新.単位CD = TBL食材.新発注単位) "
	xSql = xSql & " LEFT JOIN M_単位 AS M_単位_本部 ON M_単位_本部.単位CD = TBL食材.本部発注単位 "
	xSql = xSql & " LEFT JOIN M_単位 AS M_単価単位_本部 ON M_単価単位_本部.単位CD = TBL食材.本部在庫単位 "
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,'(本部)'+店舗名称 AS 配送名称 FROM M_店舗 WHERE 店舗区分=2 AND 企業CD = " & aglngKigyoCd & ") AS M_配送 ON TBL食材.企業CD = M_配送.企業CD AND TBL食材.配送部門CD = M_配送.店舗CD "

	xSql = xSql & " WHERE TBL食材.企業食材CD NOT IN ("
	xSql = xSql & " SELECT 食材CD FROM WH_発注入力更新 WHERE SESSIONID ='" & agstrWkID & "' AND 作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & "        AND (指定科目CD=" & aglngKamokuCd & " OR (科目CD=" & aglngKamokuCd & " AND 指定科目CD=0))"
	xSql = xSql & "      )"

	If Left(agstrShiiresakiCd, 1) = "H" Then
		xSql = xSql & " AND TBL食材.配送部門CD = " & CLng(right(agstrShiiresakiCd, 8)) & " "
	Else
		'条件が仕入先CD
		If agstrShiiresakiCd <> "0" Then
			xSql = xSql & " AND (TBL食材.仕入先CD = " & CLng(Right(agstrShiiresakiCd, 8)) & " "
			xSql = xSql & " OR TBL食材.新仕入先CD = " & CLng(Right(agstrShiiresakiCd, 8)) & ") "
			xSql = xSql & " AND (TBL食材.配送部門CD = 0 OR TBL食材.配送部門CD=" & aglngTenpoCd & ")"
		End If
		xSql = xSql & " AND Not(TBL食材.仕入先CD Is Null AND TBL食材.新仕入先CD Is Null AND TBL食材.配送部門CD = 0) "
	End If

	afGetSyokuzaiData = cfMkArraySearchData(xSql, xTemp, agstrMeisaiTbl, False)
	Select Case afGetSyokuzaiData
		Case SQL_SUCCESS, SQL_DATA_NONE
		Case Else
			Call csOutputLogTxt(Err.Number, "afGetSyokuzaiData(default.asp)：" & Err.Description & "【SQL】" & xSql, "Error", "ghf02p")
	End Select

	Exit Function
End function
%>
<%
function afUpdWorkForHattyu()
'************************************************************************
'*  関数名　　: afUpdWorkForHattyu() 
'*  版数　　　: 001
'*  機能概要　: 発注,実績データを取得してワークを更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2008/05/19 Rev 8.5.23 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xCnt

	On Error Resume Next
	afUpdWorkForHattyu = False

	xSql = " UPDATE WH_発注入力更新 SET"
	xSql = xSql & " 発注済数量=ISNULL(WK_発注済量.発注数量,0)"
	xSql = xSql & ",発注量=IsNull(WK_発注量.発注数量,0)"
	xSql = xSql & ",金額=ROUND((IsNull(WK_発注量.発注数量,0)+IsNull(WK_発注済量.発注数量,0))*入数*単価*10,1)/10"
	xSql = xSql & ",ID=IsNull(CONVERT(VARCHAR,WK_発注量.ID),'NEW')"
	xSql = xSql & ", 摘要区分 = isnull(WK_発注量.摘要区分, 0) "
	xSql = xSql & ", 摘要CD = isnull(WK_発注量.摘要CD, 0) "
	xSql = xSql & ", 摘要名称 = isnull(WK_発注量.摘要名称, '') "
	xSql = xSql & ", 摘要文言 = isnull(WK_発注量.摘要文言, '') "
	If CLng(aglngScreenPhase) = P_SCREEN_PHASE_INPUT Then
		' 発注済検索時は数量が登録されているものだけ検索対象とするので検索区分に「1」をセット
		xSql = xSql & ", 検索区分 = case when isnull(WK_発注量.発注数量, 0) > 0 then 1 else 0 end "
	Else
		' その他の検索時は全て
		xSql = xSql & ", 検索区分 = 1 "
	End If
	xSql = xSql & " FROM WH_発注入力更新 "
	'発注量(入力済み)
	xSql = xSql & " LEFT JOIN (SELECT 部門CD,科目CD,企業食材CD,納品日,ID,発注数量,発注金額 "
	xSql = xSql & " , M_摘要管理.摘要区分, H_発注F.摘要CD, M_摘要名称.摘要名称, H_発注F.摘要文言 "
	xSql = xSql & " FROM H_発注F left join (select * from M_摘要管理 where 摘要区分 <> 0) as M_摘要管理 on "
	xSql = xSql & " 	H_発注F.企業CD = M_摘要管理.企業CD and H_発注F.仕入先CD = M_摘要管理.仕入先CD "
	xSql = xSql & " left join M_摘要名称 on "
	xSql = xSql & " 	H_発注F.企業CD = M_摘要名称.企業CD and H_発注F.仕入先CD = M_摘要名称.仕入先CD "
	xSql = xSql & " 	and H_発注F.摘要CD = M_摘要名称.摘要CD "
	xSql = xSql & "		 WHERE H_発注F.企業CD = " & aglngKigyoCd 
	xSql = xSql & "		   AND 店舗CD = " & aglngTenpoCd 
	xSql = xSql & "		   AND 部門CD = " & aglngBumonCd 
	xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 0) AS WK_発注量" 
	xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_発注量.部門CD"
	xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_発注量.企業食材CD"
	xSql = xSql & "  AND WH_発注入力更新.納品日 = WK_発注量.納品日"
	xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_発注量.科目CD"
	'発注済量(締済み)
	xSql = xSql & " LEFT JOIN (SELECT 部門CD,科目CD,企業食材CD,納品日,SUM(発注数量) AS 発注数量 FROM H_発注F "
	xSql = xSql & "		 WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & "		   AND 店舗CD = " & aglngTenpoCd 
	xSql = xSql & "		   AND 部門CD = " & aglngBumonCd 
	xSql = xSql & "		   AND 発注締ﾌﾗｸﾞ = 1"
	xSql = xSql & " GROUP BY 部門CD,科目CD,企業食材CD,納品日) AS WK_発注済量" 
	xSql = xSql & "   ON WH_発注入力更新.部門CD = WK_発注済量.部門CD"
	xSql = xSql & "  AND WH_発注入力更新.食材CD = WK_発注済量.企業食材CD"
	xSql = xSql & "  AND WH_発注入力更新.納品日 = WK_発注済量.納品日"
	xSql = xSql & "  AND WH_発注入力更新.指定科目CD = WK_発注済量.科目CD"
	xSql = xSql & " WHERE WH_発注入力更新.SESSIONID = '" & agstrWkID & "'"
	xSql = xSql & " AND WH_発注入力更新.作成日時 = '" & agstrWkTime & "'"
	If CStr(agstrSyokuzaiCd) <> "" Then
		If CLng(aglngZumiKensaku) = P_SCREEN_PHASE_INPUT Then
			' 食材検索でかつ発注済検索の場合は既に更新済のものは数量0でも出力対象とする
			xSql = xSql & " and ((WH_発注入力更新.ID = 'NEW' or WH_発注入力更新.検索区分 = 1) "
			xSql = xSql & " or (WH_発注入力更新.ID <> 'NEW' and WH_発注入力更新.ID <> 'NON')) "
		Else
			xSql = xSql & " and (WH_発注入力更新.ID = 'NEW' or WH_発注入力更新.検索区分 = 1) "
		End If
		xSql = xSql & " and WH_発注入力更新.食材CD = '" & CStr(agstrSyokuzaiCd) & "' "
	Else
		xSql = xSql & " AND WH_発注入力更新.ID = 'NON'"
	End If

	objConn.execute xSql, xCnt
	If Err <> 0 Then
		Call csOutputLogtxt("afUpdWorkForHattyu(default.asp)", Err.Description & "【SQL】" & xSql, "Error", "ghf02p")
		agintError = P_ERR_ELSE
		Exit Function
	End If

	If CLng(xCnt) = 0 Then
		agstrSearchErrorMsg = "食材がヒットしませんでした"
	End If

	call csSetPGSTATUS_Bar(1)

	afUpdWorkForHattyu = True
	Exit Function
End Function
%>
<%
Function afGetDataTbl()
'************************************************************************
'*  関数名　　: function afGetDataTbl() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルから表示データ取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2008/05/19 Rev 8.5.23 新規作成 by 安倍
'************************************************************************
	Dim tempStr
	Dim xSql
	Dim xTemp
	Dim xAryTemp()

	afGetDataTbl = False
	On Error Resume Next

	Erase agstrHyojiTbl			'表示配列クリア

	xSql = "SELECT WK_食材.食材名, WK_食材.規格, WK_食材.入数, WK_食材.発注済数量"
	xSql = xSql & ",WK_食材.発注量, WK_食材.発注単位, WK_食材.納品日, WK_食材.単価"
	xSql = xSql & ",WK_食材.金額"
''	xSql = xSql & ", WK_食材.前週実績, WK_食材.前回発注日, WK_食材.前回実績"
''	xSql = xSql & ",WK_食材.ﾒﾆｭｰ分, WK_食材.調理単位, WK_食材.仕入先名, WK_食材.大分類名"
	xSql = xSql & ", WK_食材.食材CD"
''	xSql = xSql & ",WK_食材.自動計算区分,WK_食材.在庫数,WK_食材.反映期限"
''	xSql = xSql & ",WK_食材.発注方法,WK_食材.発注点,WK_食材.適正在庫"
''	xSql = xSql & ",WK_食材.安全在庫,WK_食材.自動入力,WK_食材.定量数"
''	If CStr(agstrHattyuBunruiCd) <> "0" Then
''		xSql = xSql & ", row_number() over(order by WK_食材.納品日,WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位,WK_食材.大分類CD,WK_食材.中分類CD,WK_食材.食材CD) as 行番号 "
''	Else
''		xSql = xSql & ", row_number() over(order by 大分類CD,中分類CD,食材CD) as 行番号"
''	End If
	xSql = xSql & " FROM (SELECT * FROM WH_発注入力更新 WHERE SESSIONID = '" & agstrWkID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrWkTime & "' AND 部門CD = " & aglngBumonCd
	xSql = xSql & " AND ((科目CD=" & aglngKamokuCd & " AND 指定科目CD=0) OR 指定科目CD=" & aglngKamokuCd & ")"
	If aglngDaibunruiCd <> "0" Then
		xSql = xSql & "AND 大分類CD = " & aglngDaibunruiCd & " "
	End If
	If Left(agstrShiiresakiCd, 1) = "H" Then 
		xSql = xSql & "AND 配送部門CD = " & CLng(Right(agstrShiiresakiCd, 8)) & " "
	Else
		If agstrShiiresakiCd <> "0" Then
			xSql = xSql & "AND 仕入先CD = " & CLng(agstrShiiresakiCd) & " "
		End If
	End If

	If CLng(aglngZumiKensaku) = P_SCREEN_PHASE_INPUT Then
		xSql = xSql & " and (発注量 <> 0 or 検索区分 = 1) "
	End If
	xSql = xSql & ") AS WK_食材"

	If CStr(agstrHattyuBunruiCd) <> "0" Then
		If Left(agstrHattyuBunruiCd, 1) = "1" Then
			'業態発注分類CDが検索条件
			xSql = xSql & " INNER JOIN (SELECT 食材CD,優先順位 FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "  INNER JOIN M_店舗 ON M_店舗.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD" 
			xSql = xSql & "  WHERE M_店舗.企業CD = " & aglngKigyoCd 
			xSql = xSql & "    AND M_店舗.店舗CD = " & aglngTenpoCd & " "
			xSql = xSql & "    AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & CLng(Right(agstrHattyuBunruiCd, 4)) & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ"
		Else
			'発注分類CDが検索条件
			xSql = xSql & " INNER JOIN (SELECT 食材CD,優先順位 FROM M_ｵｰﾀﾞﾌﾞｯｸ "
			xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd & " "
			xSql = xSql & "    AND 店舗CD = " & aglngTenpoCd & " "
			xSql = xSql & "    AND 発注分類CD = " & CLng(Right(agstrHattyuBunruiCd, 4)) & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ"
		End If
		xSql = xSql & " ON WK_食材.食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
	End If
	xSql = xSql & " LEFT JOIN (SELECT 仕入先CD,優先順位 AS 仕入先優先順位 FROM M_店舗仕入先選択 "
	xSql = xSql & "  WHERE 企業CD = " & aglngKigyoCd & " "
	xSql = xSql & "    AND 店舗CD = " & aglngTenpoCd & " ) AS WK_仕入先"
	xSql = xSql & " ON WK_食材.仕入先CD = WK_仕入先.仕入先CD "
	If CStr(agstrHattyuBunruiCd) <> "0" Then
		xSql = xSql & " ORDER BY WK_食材.納品日,WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位,WK_食材.大分類CD,WK_食材.中分類CD,WK_食材.食材CD"
	Else
		xSql = xSql & " ORDER BY 大分類CD,中分類CD,食材CD"
	End If

	Dim xHyojiKensuBuff
	Dim xMaxPageNumber
	If CLng(aglngScreenPhase) = P_SCREEN_PHASE_SEARCH Then
		' 検索モード時のみ
		' 表示件数をバッファ
		xHyojiKensuBuff = aglngHyojiKensu
		' 最終ページ番号を取得
		xMaxPageNumber = Fix(CLng(aglngPageCount) / CLng(aglngHyojiKensu)) + 1
		' 対象の食材が最終ページにある食材であるならば1ページ内の表示件数を調整
		If CLng(xMaxPageNumber) = CLng(aglngPageNumber) + 1 Then
			aglngHyojiKensu = aglngPageCount Mod aglngHyojiKensu
		End If
	End If

	agstrHyojiResult = cfMkSearchTbl(xSql, CLng(aglngPageHoukou), aglngHyojiKensu, aglngPageNumber, aglngPageCount, agstrHyojiTbl, false)
	Select Case agstrHyojiResult
		Case SQL_DATA_DEL, SQL_DATA_NONE
			afGetDataTbl = true
			If CLng(aglngZumiKensaku) <> P_SCREEN_PHASE_INPUT Then
				agintError = 9
			End If
			Exit Function
		Case SQL_NG
			Call csOutputLogtxt("afGetDataTbl(default.asp)", Err.Description & "【SQL】" & xSql, "Error", "ghf02p")
			agintError = P_ERR_ELSE
			Exit Function
	End Select

	If CLng(aglngScreenPhase) = P_SCREEN_PHASE_SEARCH Then
		' バッファしていた表示件数を元に戻す
		aglngHyojiKensu = CLng(xHyojiKensuBuff)
	End If
	' 検索モード時のみ
	afGetDataTbl = true
	Exit Function
End function
%>

<%
Function afWkKoushin()
'************************************************************************
'*  関数名　　: function afWkKoushin() 
'*  機能概要　: ワークテーブルを更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  更新履歴　: 2008/05/20 Rev 8.5.23 新規作成 by 安倍
'************************************************************************
	Dim xKensu		'更新データ数
	Dim xSuryo		'発注量
	Dim xZumiSuryo	'発注済量
	Dim xKingaku	'発注金額
	Dim xSql		'SQL
	Dim xIdx

	On Error Resume Next
	afWkKoushin = False

	xKensu = Request("hidDataCount")
	If xKensu = "" Then
		afWkKoushin = true
		Exit Function
	end if

	objConn.BeginTrans

	For xIdx = 0 To CInt(xKensu) - 1
		' 発注数量を取得
		xSuryo = Trim(Request("txtinSuryo" & xIdx))
		If xSuryo="" Or IsNull(xSuryo) Then
			xSuryo = 0
		End If
		' 発注数量から金額を計算
		xKingaku = CCur(xSuryo) * CCur(Request("hidIrisu" & xIdx)) * CCur(Request("hidTanka" & xIdx))

		' 発注済数量を取得
		xZumiSuryo = Trim(Request("hidHattyuZumiSuryo" & xIdx))
		If xZumiSuryo = "" Or IsNull(xZumiSuryo) Then
			xZumiSuryo  = 0
		End If
		If xZumiSuryo > 0 Then
			xKingaku = CCur(xKingaku) + (CCur(xZumiSuryo) * CCur(Request("hidIrisu" & xIdx)) * CCur(Request("hidTanka" & xIdx)))
		End If

		' 計算結果を小数点第1位で四捨五入
		xKingaku = Round(xKingaku, 1)

		xSql = "UPDATE WH_発注入力更新 SET 発注量 = " & xSuryo & ",金額 = " & xKingaku & " "
		xSql = xSql & "WHERE SESSIONID = '" & agstrWkID & "'"
		xSql = xSql & " AND 作成日時 = '" & agstrWkTime & "' "
		xSql = xSql & " AND 部門CD = " & aglngBumonCd & " "
		xSql = xSql & " AND 食材CD = '" & Request("hidSyokuzaiCd" & xIdx) & "'"
		xSql = xSql & " AND 納品日 = '" & Request("hidNouhinbi" & xIdx) & "'"
		xSql = xSql & " AND ((科目CD=" & aglngKamokuCd & " AND 指定科目CD=0) OR 指定科目CD=" & aglngKamokuCd & ")"

		objConn.execute xSql
		If Err <> 0 Then
			Call csOutputLogtxt("afWkKoushin(default.asp)", Err.Description & "【SQL】" & xSql, "Error", "ghf02p")
			objConn.RollbackTrans
			agintError = P_ERR_ELSE
			Exit Function
		End If
	Next

	objConn.CommitTrans	'ｺﾐｯﾄ
	afWkKoushin = true
	Exit Function
End function
%>

<%
Function afGetAddSyokuzaiDispPages
'************************************************************************
'	検索食材がどの位置に表示されるのか調べる
'	引数		：発注想定日
'	戻り値		：True:正常、False:異常
'	更新履歴	：2008/05/21 Rev 8.5.23 新規作成 by 安倍
'************************************************************************
	Dim xSQL
	Dim xMaxNumber
	Dim xRowNumber
	Dim xPageNumber
	Dim xPageRowNumber

	afGetAddSyokuzaiDispPages = False

	' 指定食材を表示順に並べた際の行番号を取得
	xSQL = "select DWH_発注入力更新.行番号 from ( "
	xSQL = xSQL & " select 食材CD, "
	If CStr(agstrHattyuBunruiCd) <> "0" Then
		xSQL = xSQL & " row_number() over(order by 納品日, 優先順位, 大分類CD, 中分類CD, 食材CD) as 行番号 "
	Else
		xSQL = xSQL & " row_number() over(order by 大分類CD,中分類CD,食材CD) as 行番号 "
	End If
	xSQL = xSQL & " from WH_発注入力更新 "
	xSQL = xSQL & " where SESSIONID = '" & agstrWkID & "' and 作成日時 = '" & agstrWkTime & "' "
	xSQL = xSQL & " and 検索区分 = 1 ) as DWH_発注入力更新 "
	xSQL = xSQL & " where DWH_発注入力更新.食材CD = '" & CStr(agstrSyokuzaiCd) & "' "

	Select Case cfGetSearchData(xSQL, xRowNumber, false)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			agintError = P_ERR_SEARCH_NONE
			Exit Function
		Case Else
			Call csOutputLogTxt(Err.Number, "afGetAddSyokuzaiDispPages(default.asp) : " & Err.Description & "【SQL】" & xSQL, "Error", "ghf02p")
			agintError = P_ERR_ELSE
			Exit Function
	End Select

	' 取得した行番号から表示ページ番号、表示行数を取得
''	xPageNumber = Fix(CLng(xRowNumber) / CLng(aglngHyojiKensu)) + 1
	xPageNumber = Fix((CLng(xRowNumber) / CLng(aglngHyojiKensu)) + 0.9)
	xPageRowNumber = CLng(xRowNumber) - ((CLng(xPageNumber) - 1) * CLng(aglngHyojiKensu))

	' ページ遷移用の各変数を初期化する
	aglngPageHoukou = 1
	' ページ番号を検索した食材のあるページの1ページ前に設定
	aglngPageNumber = (CLng(xPageNumber) - 2) * CLng(aglngHyojiKensu)
	aglngSelPage    = xPageNumber - 1
	' 検索結果全体での検索食材の位置を設定
	aglngRowNumber  = xRowNumber
	' 検索食材の表示ページ内での位置を設定
	aglngPageRowNumber = xPageRowNumber

	afGetAddSyokuzaiDispPages = True
	Exit Function
End Function
%>
<%
Sub asKoushinHTML(apintError, apstrShime)
'************************************************************************
'	共通関数などから使用される画面表示処理
'	引数		：apintError: エラーコード, apstrShime: 締時刻
'	戻り値		：無し
'	更新履歴	：2008/05/22 Rev 8.5.23 新規作成 by 安倍
'************************************************************************
	Dim xStr

	call csSetPGSTATUS_F
	call csClsPGSTATUS
%>
<script Language="JavaScript">
<!--
	//更新前チェック(ダミー)
	function ChkKoushin() {
		return true;
	}
	function DelWkTime() {
		frmMeisai.hidWkTime.value=''
	}
	history.forward();
//-->
</script>
</head>
	<body topmargin="2px" bottommargin="2px" leftmargin="2px" rightmargin="2px" style="overflow: hidden;">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="95%" width="95%">
			<tr align="center"><td NOWRAP align="center">
<%	select case apintError %>
<%		case 0	%>
<%			'更新不可	%>
				<font color="red"><strong>締時間をまたいでの<br>発注入力はできません</strong></font>
<%		case 1	%>
<%			'更新失敗 %>
				<font color="red"><strong>発注データの更新に失敗しました</strong></font>
<%		case 2	%>
<%			'更新正常終了	%>
				<font color="red"><strong>発注データを確かに更新しました</strong></font>
<%		case 3	%>
<%			'仕入先移動ボタン押下時
			' PDA版にはこの機能はないのでここは通らない
%>
<%		case 4, 8	'他ユーザからの先更新
			'ワークテーブルのデータ削除
			xStr = "DELETE FROM WH_発注入力更新 "
			xStr = xStr & "WHERE (SESSIONID = '" & agstrWkID & "') AND (作成日時 = '" & agstrWkTime & "') "
			objConn.execute(xStr)
			if err <> 0 then
				Call csOutputLogTxt(Err.Number, "asKoushinHTML(default.asp) : " & Err.Description & "【SQL】" & xStr, "Error", "ghf02p")
				err=0
			end if
%>
<%			If CStr(apintError) = "4" Then %>
				<font color="red" ><strong>他ユーザからの更新がありました<br>検索からやり直してください</strong></font>
<%			Else %>
				<font color="red" ><strong>一部の食材は締められています<br>検索からやり直してください</strong></font>
<%			End If %>
<%		case 5	%>
<%			'更新データなし終了	%>
				<font color="red"><strong>更新するデータがありませんでした</strong></font>
<%		case 9	%>
<%			''表示データ無し	%>
				<font color="red"><strong>検索データはありませんでした</strong></font>
<%			call cfSrchWriteEndLog(false,agResWKTime)	%>
<%		case P_ERR_ELSE	%>
				<font color="red"><strong>処理がタイムアウトになりました。時間をおいて再度実行してください</strong></font>
<%	end select	%>

				<br><br>
				<input type="button" class="input_button" name="btnErrBack" value="&nbsp;戻る&nbsp;" onclick="frmBack.submit();">
		</table>
	<form name="frmBack" method="post" action="../ghf01p/default.asp" target=""></form>
	</body>
</html>
<%
	Exit Sub
End Sub
%>
<%
Sub asTimeoutHTML(apintWhich)
'************************************************************************
'	仕入先に締時刻が過ぎているものがあった時のHTML文作成
'	引数		：apintWhich 0: 読込時エラー 1:更新時エラー
'	戻り値		：無し
'	更新履歴	：2008/05/22 Rev 8.5.23 新規作成 by 安倍
'************************************************************************
	Dim xMsg
	Dim xIdx

	call csSetPGSTATUS_F
	call csClsPGSTATUS

	if cint(apintWhich) = 1 then
		xMsg="更新が終了しました<br>締時間をまたいで入力したので<br>以下の仕入先は更新できませんでした"
	else
		xMsg="以下の仕入先は締時間をまたいで入力したので<br>発注入力できませんでした"
	end if
%>
<script Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
	</head>
	<body topmargin="2px" bottommargin="2px" leftmargin="2px" rightmargin="2px" style="overflow: hidden;">
		<table WIDTH=95% HEIGHT=95% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
		<TR><TD NOWRAP align=center valign=top>
			<font color="red"><strong><%=xMsg%></strong></font><br>
			<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="70%" nowrap align=left>
						<font color="white">仕入先名</font></td>
					<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="30%" nowrap align=left>
						<font color="white">締時間</font></td>
				</tr>
<%		for xIdx=0 to ubound(agstrHyojiTbl,2) %>
				<tr height="20px" bgcolor="<% = ORDER_TABLE_FIELD %>">
					<td NOWRAP><% = cfSetSpace(agstrHyojiTbl(1,xIdx)) %></td>
					<td NOWRAP><% = cfSetSpace(agstrHyojiTbl(2,xIdx)) %></td>
				</tr>
<%		next %>
			</table>
			<input type="button" class="input_button" name="btnErrBack" value="&nbsp;戻る&nbsp;" onclick="frmBack.submit();">
		</TD></TR>
		</TABLE>
		<form name="frmBack" method="post" action="../ghf01p/default.asp" target=""></form>
	</body>
</html>
<%
	Exit Sub
End Sub
%>
<%
Sub asDisplayMsg
'************************************************************************
'	エラーメッセージ表示
'	引数		：無し
'	戻り値		：無し
'	更新履歴	：2008/05/22 Rev 8.5.23 新規作成 by 安倍
'************************************************************************
	Dim xstrMsg

	call csSetPGSTATUS_F
	call csClsPGSTATUS

	Select Case agintError
		Case P_ERR_UPD_SUCCESS
			xstrMsg = "発注データを確かに更新しました"
		Case P_ERR_UPD_FAILED
			xstrMsg = "発注データの更新に失敗しました"
		Case P_ERR_UPD_NONE
			xstrMsg = "更新するデータがありませんでした"
		Case P_ERR_UPD_ANOTHER
			xstrMsg = "他ユーザからの更新がありました<br>検索からやり直して下さい"
		Case P_ERR_SHUTDOWN
			xstrMsg = "食材はすでに締められています<br>検索からやり直して下さい"
		Case P_ERR_SEARCH_NONE
			xstrMsg = "検索データはありませんでした"
		Case P_ERR_PAST_HATTYUDAY
			xstrMsg = "入力した発注日を過ぎました<br>発注条件指定からやり直して下さい"
		Case P_ERR_NOTHING_TENPO
			xstrMsg = "店舗マスタに登録がありません"
		Case Else
			xstrMsg = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
	End Select
%>
	<body topmargin="2px" bottommargin="2px" leftmargin="2px" rightmargin="2px" style="overflow: hidden;">
	<table border="0" cellpadding="0" cellspacing="0" align="center" width="95%" height="95%">
		<tr align="center"><td>
			<center>
				<font class="ERROR_MSG"><strong><%=xstrMsg%></strong></font>
				<br><br>
				<input type="button" class="input_button" name="btnErrBack" value="&nbsp;戻る&nbsp;" onclick="frmBack.submit();">
			</center>
		</td></tr>
	</table>
	<form name="frmBack" method="post" action="../ghf01p/default.asp" target=""></form>
	</body>
</html>
<%
End Sub
%>

<%
Sub asSetArgument
	' 画面遷移情報
	If IsNull(Request("hidPhaseMine")) Or CStr(Request("hidPhaseMine")) = "" Then
		' 初回の画面表示時のみこっち
		aglngScreenPhase		= Request("hidScreenPhase")
		If IsNull(aglngScreenPhase) Or aglngScreenPhase = "" Then
			' 画面遷移情報が渡ってきてないのは異常扱い
			aglngScreenPhase = P_SCREEN_PHASE_NORMAL
		End If
	Else
		aglngScreenPhase		= Request("hidPhaseMine")
	End If

	' 発注済検索フラグ(1:発注済検索)
	aglngZumiKensaku		= Request("hidZumiKensaku")
	If IsNull(aglngZumiKensaku) Or aglngZumiKensaku = "" Then
		aglngZumiKensaku = aglngScreenPhase
	End If
	' SESSIONID
	agstrWkID			= Request("hidSessionId")
	If IsNull(agstrWkID) Or agstrWkID = "" Then
		agstrWkID = Session.SessionId
	End If

	agstrWkTime			= Request("hidWkTime")
	If IsNull(agstrWkTime) Or agstrWkTime = "" Then
		agstrWkTime = cfSetDatetime()
	End If

	' 更新チェック日時
	agstrChkTime		= Request("hidChkTime")
	If IsNull(agstrChkTime) Or agstrChkTime = "" Then
		' 他ユーザ更新チェック日時に値が設定されていないのでセット
		agstrChkTime = cfSetDatetime()
	End If

	' ユーザID
	aglngUserCd			= Session("LogonID")
	' 企業CD
	aglngKigyoCd			= Request("hidKigyoCd")
	If IsNull(aglngKigyoCd) Or aglngKigyoCd = "" Then
		aglngKigyoCd = Session("wk_ComCd")
	End If
	' 店舗CD
	aglngTenpoCd			= Request("hidTenpoCd")
	If IsNull(aglngTenpoCd) Or aglngTenpoCd = "" Then
		aglngTenpoCd = Session("wk_BrcCd")
	End If
	' 部門CD
	aglngBumonCd			= Request("hidBumonCd")
	If IsNull(aglngBumonCd) Or aglngBumonCd = "" Or aglngBumonCd = "NOSELECT" Then
		aglngBumonCd = "1"
	End If
	' 科目CD
	aglngKamokuCd			= Request("hidKamokuCd")
	If IsNull(aglngKamokuCd) Or aglngKamokuCd = "" Or aglngKamokuCd = "NOSELECT" Then
		aglngKamokuCd = "0"
	End If
'*********************************** upd-start Ver002 By 鈴木 『発注想定日』を『納品日』に変更
	'納品日
	agstrNouhinDate = Request("hidNouhinDate")
	If IsNull(agstrNouhinDate) Or agstrNouhinDate = "" Then
		agstrNouhinDate = ""
	End If
'	' 発注想定日
'	agstrHattyuDate			= Request("hidHattyuDate")
'	If IsNull(agstrHattyuDate) Or agstrHattyuDate = "" Then
'		agstrHattyuDate = ""
'	End If
'*********************************** upd-end   Ver002 By 鈴木
	' 画面最大表示件数
	aglngHyojiKensu			= Request("hidHyojiKensu")
	If IsNull(aglngHyojiKensu) Or aglngHyojiKensu = "" Then
		aglngHyojiKensu = 5
	End If
	' 発注分類CD (業態発注分類選択時先頭に'G'付き。コードは4桁0フォーマット)
	agstrHattyuBunruiCd		= Request("hidHattyuBunruiCd")
	If IsNull(agstrHattyuBunruiCd) Or agstrHattyuBunruiCd = "" Or agstrHattyuBunruiCd = "NOSELECT" Then
		agstrHattyuBunruiCd = "0"
	End If
	' 仕入先CD (配送部門時、先頭に'H'付き。コードは8桁0フォーマット
	agstrShiiresakiCd		= Request("hidShiiresakiCd")
	If IsNull(agstrShiiresakiCd) Or agstrShiiresakiCd = "" Or agstrShiiresakiCd = "NOSELECT" Then
		agstrShiiresakiCd = "0"
	End If
	'　大分類CD
	aglngDaibunruiCd		= Request("hidDaibunruiCd")
	If IsNull(aglngDaibunruiCd) Or aglngDaibunruiCd = "" Or aglngDaibunruiCd = "NOSELECT" Then
		aglngDaibunruiCd = "0"
	End If
	' 現在ページ先頭位置 (データ全体の中で位置)
	aglngPageNumber			= Request("hidPageNumber")
	If IsNull(aglngPageNumber) Or aglngPageNumber = "" Then
		aglngPageNumber = 1
	End If
	' データ全体の件数
	aglngPageCount			= Request("hidPageCount")
	If IsNull(aglngPageCount) Or aglngPageCount = "" Then
		aglngPageCount = 0
	End If
	' 検索方向 (0:初回、1:次のページ、その他：前のページ)
	aglngPageHoukou			= Request("hidPageHoukou")
	If IsNull(aglngPageHoukou) Or aglngPageHoukou = "" Then
		aglngPageHoukou = 0
	End If
	' 現在選択ﾍﾟｰｼﾞ番号
	aglngSelPage			= Request("hidSelPage")
	If IsNull(aglngSelPage) Or aglngSelPage = "" Then
		aglngSelPage = 1
	End If
	' 検索食材CD
	agstrSyokuzaiCd			= Request("txtinSyokuzaiCd")
	If IsNull(agstrSyokuzaiCd) Then
		agstrSyokuzaiCd = ""
	End If

	agstrSearchErrorMsg = ""
End Sub
%>



