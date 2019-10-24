<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要	: 週間発注入力：メイン
'*  備考		:
'*				: 2002/09/18 Ver 001 版数を001とする  by 山村
'*				: 2003/02/06 Ver 1.2.3 ｶﾚﾝﾀﾞの設定方法変更  by 山村
'*				: 2003/05/01 Ver 3.5.1 店舗では配送分を出さないように変更  by 山村
'*				: 2003/08/05 Ver 3.8.5 更新時の発注締め時間ﾁｪｯｸの修正  by 藤田
'*				: 2003/09/05 Ver 3.9.5 部門表示および部門が未選択時は発注条件指定画面に遷移  by 山村
'*				: 2003/12/12 Ver 3.12.16 部門別発注分類対応  by 山村
'*				: 2004/02/13 Ver 4.2.13 操作監視履歴作成処理追加  by toho大森
'*				: 2004/03/11 Ver 4.3.10 操作監視履歴に検索完了時間を更新するように変更  by 山村
'*				: 2004/08/06 Rev 4.8.6 基点日設定追加対応  by toho大森
'*				: 2004/09/28 Rev 4.9.28 新食材の取扱終了日、開始日の判断部修正  by 山村
'*				: 2005/02/10 Rev 5.2.10 ASPｽｸﾘﾌﾟﾄのﾀｲﾑｱｳﾄを設定(600s)  by 山村
'*				: 2005/06/13 Rev 5.6.13 基点日設定追加対応(翌日)  by toho大森
'*				: 2005/06/20 Rev 5.6.20 金額計算時に発注入数を加味するように修正  by toho大森
'*				: 2005/07/12 Rev 5.7.12 科目・配送部門・配送パターン対応  by toho大森
'*				: 2005/09/22 Rev 5.9.22 発注分類選択なし制御対応 by toho大森
'*				: 2005/09/26 Rev 5.9.26 発注分類無しの対応 by toho大森
'*				: 2005/09/26 Rev 5.9.26 発注分類無しの対応 by toho大森
'*				: 2005/10/04 Rev 5.10.4 基本配送ﾊﾟﾀｰﾝが設定されていない場合のバグ修正  by 山村
'*				: 2005/12/27 Rev 5.12.27 配送部門CDが未設定時のデータ更新障害対応 by 安倍
'*				: 2006/08/04 Rev 6.8.4 科目指定→指定なし時に正しく表示されないバグ修正 by 山村
'*				: 2006/10/13 Rev 6.10.13 発注分類の初期値（発注条件指定）がに正しく表示されないバグ修正 by 山村
'*				: 2007/06/12 Rev 7.6.12 発注摘要入力対応、ﾚｽﾎﾟﾝｽ改善 by 山村
'*				: 2007/08/06 Rev 7.8.6 発注済検索ボタン機能変更対応 by 飯塚
'*				: 2007/11/12 Rev 7.11.12 発注入力日から日付またぎした場合の不具合に対応 by 安倍
'*				: 2008/04/25 Rev 8.4.25 [食材名]での絞込機能追加対応　by 大庭 
'*				: 2008/05/23 Rev 8.5.23 仕入先取引終了日の判断追加対応　by 大庭 
'*				: 2009/02/18 Rev 9.2.18 イートアンド対応　by M.Iiduka
'*				: 2010/09/01 Rev 10.9.1 ユーザ単位での保存機能対応 by 山村
'*				: 2011/01/28 Rev 11.1.28 meisai.aspのバグ修正 by 鈴木
'*				: 2011/03/31 Rev 11.3.31 iPhone/iPad対応 by 鈴木
'*				: Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'*				: Rev 12.2.14 店舗単価対応、操作ログ出力対応 by 田坂
'*				: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: Rev 12.8.3 配送パターンが複数の場合に締時間チェックが正しく行なわれないバグ修正 by 鈴木
'*              : Rev 12.12.20 食材ｶﾅ名検索対応  by 吉村
'*              : Rev 15.4.8 店舗名に & が入ると各フレームに渡している値が店舗名以降正しく渡らないバグ修正 by tamura
'*              : Rev 18.7.20  【保守対応】タイムアウト対応 LOOP JOIN 追加 by tamura
'*				: Rev 18.9.21  内部エラーとタイムアウト調査 by 松尾み
'************************************************************************
%>
<!-- Revision 18.9.21 -->
<%
	SESSION("PROCID") = "GHF110"	

	'ﾒｲﾝ処理
	Call asMain
%>

<%
Sub asMain()
	
	'変数宣言
	Dim xlngTenpoCd		'店舗CD
	Dim xstrTenpoNm		'店舗名
	Dim xstrBaseDay		'基点日
	Dim xstrHattyuDay	'発注日
	Dim xlngBumonCd		'部門CD
	Dim xlngKamokuCd	'科目CD
	Dim xlngHBunruiCd	'発注分類CD
	Dim xintTenpoKbn	'店舗区分
	Dim xintZensyu		'前週表示区分
	Dim xintBaseYoubi	'基点曜日
	Dim xintChangeYoubi	'切替曜日
	Dim xintDefDisp		'初期表示
	Dim xintDateSpan	'日付間隔(Temp)
	Dim xintDateSpan2	'日付間隔(Temp)
	Dim xstrWkTime		'ﾜｰｸ日付
	Dim xstrToday		'当日度(発注日切替時間考慮)
	Dim xstrTempTbl()	'Temp配列
	Dim xTemp			'Temp変数
	Dim xQueryTitle		'TITLE画面へのクエリ文字列
	Dim xQueryKensaku	'検索画面へのクエリ文字列
	
	'ｾｯｼｮﾝの値設定
	Call cfSessionSet
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	If Session("Wk_ComType") = "3" Then
		Call csCheckUseFunction("GHF010")
	Else
		Call csCheckUseFunction(SESSION("PROCID"))
	End If
	
	'M_ｺﾝﾄﾛｰﾙからﾃﾞｰﾀ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	Select Case cfGetSearchData(xStr, xTemp, True)
		Case SQL_DATA_NONE,SQL_NG
			Response.Redirect("error.asp?errorCd=99")
			
	End Select
	'発注日設定
	xstrWkTime = Format(now(),"yyyy/mm/dd") & " " & Format(now(),"hh:nn:ss")
	If CStr(xTemp) > CStr(mid(xstrWkTime,12,5)) Then
		'ｼｽﾃﾑ日付－1
		xstrToday = Format(dateadd("d",-1,xstrWkTime),"yyyy/mm/dd")
	Else
		'ｼｽﾃﾑ日付
		xstrToday = Format(xstrWkTime,"yyyy/mm/dd")
	End If
	
	If Request("hidTenpoCd") = "" Then
		'メニューから起動の場合
		xStr = ""
		xStr = xStr & "SELECT M_店舗.店舗名称"
		xStr = xStr & "     , M_店舗.店舗区分"
		xStr = xStr & "     , IsNull(H_発注方法管理F_USER.規定部門CD,H_発注方法管理F.規定部門CD)"
		xStr = xStr & "     , CASE WHEN IsNull(H_発注方法管理F_USER.既定発注分類種別, H_発注方法管理F.既定発注分類種別) = 0"
		xStr = xStr & "            THEN CONVERT(VARCHAR,IsNull(H_発注方法管理F_USER.規定発注分類,H_発注方法管理F.規定発注分類))"
		xStr = xStr & "            ELSE '1' + RIGHT('0000' + CONVERT(VARCHAR,IsNull(H_発注方法管理F_USER.規定発注分類,H_発注方法管理F.規定発注分類)),4)"
		xStr = xStr & "        END "
		xStr = xStr & "     , IsNull(H_発注方法管理F_USER.規定発注区分,H_発注方法管理F.規定発注区分)"
		xStr = xStr & "     , IsNull(H_発注方法管理F_USER.切替曜日,H_発注方法管理F.切替曜日)"
		xStr = xStr & "     , IsNull(H_発注方法管理F_USER.基点曜日,H_発注方法管理F.基点曜日)"
		xStr = xStr & "     , IsNull(H_発注方法管理F_USER.初期表示,H_発注方法管理F.初期表示) "	
		xStr = xStr & "  FROM M_店舗 "
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       H_発注方法管理F" 
		xStr = xStr & "    ON M_店舗.店舗CD = H_発注方法管理F.店舗CD"
		xStr = xStr & "   AND M_店舗.企業CD = H_発注方法管理F.企業CD"
		xStr = xStr & "   AND H_発注方法管理F.設定ﾕｰｻﾞID = ''"
		xStr = xStr & "  LEFT JOIN"
		xStr = xStr & "       H_発注方法管理F H_発注方法管理F_USER" 
		xStr = xStr & "    ON M_店舗.店舗CD = H_発注方法管理F_USER.店舗CD"
		xStr = xStr & "   AND M_店舗.企業CD = H_発注方法管理F_USER.企業CD"
		xStr = xStr & "   AND H_発注方法管理F_USER.設定ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xStr = xStr & " WHERE M_店舗.企業CD = " & Session("wk_ComCD")
		xStr = xStr & "   AND M_店舗.店舗CD = " & Session("wk_BrcCD")
		xStr = xStr & "   AND (M_店舗.店舗区分 = 0 OR M_店舗.店舗区分 = 2)"
		'SQL実行
		Select Case cfMkArraySearchData(xStr, xTemp, xstrTempTbl, True)
			Case SQL_DATA_NONE,SQL_NG
				Response.Redirect("error.asp?errorCd=99")
				
			Case SQL_SUCCESS
				xlngTenpoCd  = Session("wk_BrcCD")
				xstrTenpoNm  = xstrTempTbl(0,0)
				xintTenpoKbn = xstrTempTbl(1,0)
				If isNull(xstrTempTbl(2,0)) Then
					xlngBumonCd     = 0
					xlngHBunruiCd   = 0
					xintZensyu      = 0
					xintChangeYoubi = 1
					xintBaseYoubi   = 2
					xintDefDisp     = 1
				Else	
					xlngBumonCd     = xstrTempTbl(2,0)
					xlngHBunruiCd   = xstrTempTbl(3,0)
					xintZensyu      = xstrTempTbl(4,0)
					xintChangeYoubi = xstrTempTbl(5,0)
					xintBaseYoubi   = xstrTempTbl(6,0)
					If xlngHBunruiCd <> "0" Then
						xintDefDisp = xstrTempTbl(7,0)
					Else
						xintDefDisp = 1
					End If
				End If
		End Select
		xstrHattyuDay = xstrToday
		
	Else
		'発注条件設定(ghf010)から起動の場合
		xlngTenpoCd     = Request("hidTenpoCd")
		xstrTenpoNm     = Request("hidTenpoNm")
		xstrHattyuDay   = Request("hidHacchuDay")
		xlngBumonCd     = Request("hidBumonCd")
		xlngHBunruiCd   = Request("hidHBunruiCd")
		xlngKamokuCd    = Request("hidKamoku")
		xintZensyu      = Request("hidZensyuRiyou")
		xintChangeYoubi = Request("hidChangeYoubi")
		xintBaseYoubi   = Request("hidBaseYoubi")
		xintDefDisp     = Request("hidSyokiHyoji")
		'店舗区分取得
		xStr = ""
		xStr = xStr & "SELECT M_店舗.店舗区分"
		xStr = xStr & "  FROM M_店舗"
		xStr = xStr & " WHERE M_店舗.企業CD = " & Session("wk_ComCD")
		xStr = xStr & "   AND M_店舗.店舗CD = " & xlngTenpoCd
		If cfGetSearchData(xStr, xintTenpoKbn, True) <> SQL_SUCCESS Then
			Response.Redirect("error.asp?errorCd=99")
			
		End If
	End If

	'部門選択チェック
	xStr = ""
	xStr = xStr & "SELECT 部門名称"
	xStr = xStr & "  FROM M_部門"
	xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")
	xStr = xStr & "   AND 店舗CD = " & xlngTenpoCd
	xStr = xStr & "   AND IsNull(M_部門.終了日付,'9999/99/99') >='" & format(now,"yyyy/mm/dd") & "'"
	If CInt(xlngBumonCd) = 0 Then
		If cfGetSearchData(xStr, xTemp, True) = SQL_SUCCESS Then
			'部門が存在する場合
			Response.Redirect("../ghf010/default.asp?pPop=1")
		End If
	Else
		xStr = xStr & "   AND 部門CD = " & xlngBumonCd
		If cfGetSearchData(xStr, xTemp, True) <> SQL_SUCCESS Then
			'部門が存在しない場合
			Response.Redirect("../ghf010/default.asp?pPop=1")
		End If
	End If
	
	'切替日と基点日の差を算出
	xintDateSpan = CInt(WeekDay(xstrHattyuDay)) - CInt(xintChangeYoubi)
	If CInt(xintDateSpan) < 0 Then
		xintDateSpan = CInt(xintDateSpan) + 7 
	End If
	xintDateSpan2 = CInt(xintBaseYoubi) - CInt(xintChangeYoubi)
	If CInt(xintDateSpan2) < 0 then
		xintDateSpan2 = CInt(xintDateSpan2) + 7
	End If
	
	'基点日の算出
	xintDateSpan = CInt(xintDateSpan2) - CInt(xintDateSpan)

	'当日・前日・前々日・翌日 → 追加
	Select Case CInt(xintBaseYoubi)
		Case 10
			xstrBaseDay = Format(xstrHattyuDay,"yyyy/mm/dd")
		Case 11
			xstrBaseDay = Format(dateadd("d",-1,xstrHattyuDay),"yyyy/mm/dd")
		Case 12
			xstrBaseDay = Format(dateadd("d",-2,xstrHattyuDay),"yyyy/mm/dd")
		Case 13
			xstrBaseDay = Format(dateadd("d",1,xstrHattyuDay),"yyyy/mm/dd")
		Case else
			xstrBaseDay = Format(dateadd("d",CInt(xintDateSpan),xstrHattyuDay),"yyyy/mm/dd")
	End Select
	
	'クエリ文字列作成
	xQueryTitle = "hidHattyuDay=" & xstrToday
	xQueryKensaku = ""
	xQueryKensaku = xQueryKensaku & "hidTenpoCd="     & xlngTenpoCd
	xQueryKensaku = xQueryKensaku & "&hidTenpoNm="    & Server.URLEncode(xstrTenpoNm)
	xQueryKensaku = xQueryKensaku & "&hidBaseDay="    & xstrBaseDay
	xQueryKensaku = xQueryKensaku & "&hidHattyuDay="  & xstrHattyuDay
	xQueryKensaku = xQueryKensaku & "&hidBumonCd="    & xlngBumonCd
	xQueryKensaku = xQueryKensaku & "&hidHBunruiCd="  & xlngHBunruiCd
	xQueryKensaku = xQueryKensaku & "&hidSyokiHyoji=" & xintDefDisp
	xQueryKensaku = xQueryKensaku & "&hidTenpoKbn="   & xintTenpoKbn
	xQueryKensaku = xQueryKensaku & "&hidZensyu="     & xintZensyu
	xQueryKensaku = xQueryKensaku & "&hidKamokuCd="   & xlngKamokuCd
	xQueryKensaku = xQueryKensaku & "&hidFlgGhf010="  & Request("hidFlgGhf010")

    '操作ログ出力(画面起動)
    Call asPutUserActionLog_Start(xlngTenpoCd,xlngBumonCd,xlngKamokuCd,xstrHattyuDay)

	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'タブレットの場合 ⇒ 検索画面へ遷移
		Response.Redirect("kensaku_ipad.asp?" & xQueryKensaku)
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'スマートフォンの場合 ⇒ 検索画面へ遷移
		Response.Redirect("kensaku_iphone.asp?" & xQueryKensaku)
		Exit Sub
	End If
	'PCログオンの場合 ⇒ フレーム分けHTMLを作成
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>週間発注入力</title>
</head>
<frameset rows="210px,113px,*" border="1" framespacing="0" cols="*">
	<frameset cols="*,375px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp?<%= xQueryTitle%>" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp?<%= xQueryKensaku%>" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>
		<!--明細部分のファイル指定(上)-->
		<frame name="fraChangePage" scrolling="no" src="../null.asp" marginheight="2px" marginwidth="5px" noresize>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai"  frameborder="no"  border="0" scrolling="auto" src="../null.asp" marginwidth="5px">
</frameset>
	
<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>
<%
End Sub
%>
