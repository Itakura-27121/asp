<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.21 -->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2002/02/28 Ver 001 版数を001とする  by 田代
'*              : 2003/12/02 Rev 3.12.2 未来日付の許可  by 山村
'*              : 2005/04/06 Rev 5.4.6 配送センター対応  by toho大森
'*              : 2005/04/17 Rev 5.5.17 科目対応  by toho大森
'*              : 2005/04/17 Rev 5.8.26 検索部ﾚｲｱｳﾄ変更、食材追加Windowの保持(閉じない)  by 山村
'*              : 2005/10/05 Rev 5.10.11 客注対応 レイアウト変更 by 安倍
'*              : 2005/12/19 Rev 5.12.21 ﾋﾟｯｷﾝｸﾞ日追加対応 by 安倍
'*              :                        M_在庫ｺﾝﾄﾛｰﾙに登録がない場合にG_在庫Fへの操作を行わないように変更 by 安倍
'*              : 2006/05/18 Rev 6.5.18 ﾏｲﾅｽ時のバグ修正 by 安倍
'*              : 2006/08/24 Rev 6.8.24 店舗内の別部門への振替が出来ない不具合に対応 by 安倍
'*              : 2008/08/22 Rev 8.8.22 本部振替未確定一覧から遷移した場合にピッキング日が正しく設定されない場合がある
'*              :                       不具合に対応 by 安倍
'*              : 2008/12/09 Rev 8.12.09 G_在庫FがINSERTされる場合のバグ対応 by大庭
'*              : 2009/08/24 Rev 9.8.24 本部未確定一覧より遷移時、同一発注日、納品日で同一食材の確定ができないバグ修正 by山村
'*              : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'*              : 2011/07/29 Rev 11.7.29 閉じる⇒キャンセルとするとエラーになるバグ修正 by M.Iiduka
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 22.1.19 No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 井上
'*              : Rev 22.1.21 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材振替入力</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GGF030"

    Dim aglngKigyoCd			        '所属企業コード
    Dim aglngTenpoCd			        '所属店舗コード
    Dim agstrTenpoNm			        '所属店舗名
    Dim agintTenpoKbn			        '店舗区分【0：店舗 1：本部】

    Dim agstrProcID                     'プログラムID
    Dim agstrFurikaebi                  '振替日
    Dim agstrNouhinbi                   '納品日
    Dim aglngShimeFlg                   '締フラグ
    Dim aglngSakiTenpoCd                '振替先店舗CD
    Dim agstrSakiTenpoNm                '振替先店舗名称
    Dim aglngSakiBumonCd                '振替先部門CD
    Dim agstrSakiBumonNm                '振替先部門名称
    Dim aglngMotoTenpoCd                '振替元店舗CD
    Dim agstrMotoTenpoNm                '振替元店舗名称
    Dim aglngMotoBumonCd                '振替元部門CD
    Dim agstrMotoBumonNm                '振替元部門名称
    Dim aglngFurikaeKbn                 '振替区分

    Dim aglngKamokuCd					'科目CD
    Dim agstrKamokuNm					'科目名称
'' add-sta 2005/10/11 by H.Abe
	Dim aglngKanriNumber				'管理番号
'' add-end 2005/10/11 by H.Abe

	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'セッションの値設定
	call cfSessionSet
	
 	' ユーザ使用制限チェック
'	Call csCheckUseFunction(SESSION("PROCID"))

   '情報取得
    call asGetParams

    '締済みのものが既に確定されていないかチェック
    if aglngShimeFlg = "1" then
        if afChkShime() = false then exit sub
    end if
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="200px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,480px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp?hidProcID=<%=agstrProcID%>
			&hidFurikaebi=<%=agstrFurikaebi%>&hidNouhinbi=<%=agstrNouhinbi%>&hidShimeFlg=<%=aglngShimeFlg%>
			&hidSakiTenpoCd=<%=aglngSakiTenpoCd%>&hidSakiTenpoNm=<%=agstrSakiTenpoNm%>
			&hidSakiBumonCd=<%=aglngSakiBumonCd%>&hidSakiBumonNm=<%=agstrSakiBumonNm%>
			&hidMotoTenpoCd=<%=aglngMotoTenpoCd%>&hidMotoTenpoNm=<%=agstrMotoTenpoNm%>
			&hidMotoBumonCd=<%=aglngMotoBumonCd%>&hidMotoBumonNm=<%=agstrMotoBumonNm%>
			&hidFuriKbn=<%=aglngFurikaeKbn%>
			&hidKamokuCd=<%=aglngKamokuCd%>&hidKamokuNm=<%=agstrKamokuNm%>&hidKanriNumber=<%=cfSetZero(aglngKanriNumber)%>"
	        marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?hidProcID=<%=agstrProcID%>
			&hidFuriYMD=<%=agstrFurikaebi%>&hidShimeFlg=<%=aglngShimeFlg%>" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--プレビュー部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	
	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>
	<%
end sub

Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams()
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し3
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2005/04/17 Ver 002 科目対応  by toho大森
'*            : 2005/10/11 Rev 5.10.11 客注対応 by 安倍
'************************************************************************
	aglngKigyoCd = Session("wk_ComCD")		        '企業CD
	aglngTenpoCd = Session("wk_BrcCD")		        '店舗CD
    agstrTenpoNm = Session("wk_BrcName")            '店舗名

    agstrProcID = Request("hidProcID")              'プログラムID
    agstrFurikaebi = Request("hidFuriYMD")          '振替日
    if agstrProcID = "GGF010" then
        agstrNouhinbi = agstrFurikaebi
    else
        agstrNouhinbi = ""
    end if
    aglngShimeFlg = Request("hidShimeFlg")          '締フラグ
    aglngSakiTenpoCd = Request("hidSakiTenpoCd")    '振替先店舗CD
    agstrSakiTenpoNm = Request("hidSakiTenpoNm")    '振替先店舗名称
    aglngSakiBumonCd = Request("hidSakiBumonCd")    '振替先部門CD
    agstrSakiBumonNm = Request("hidSakiBumonNm")    '振替先部門名称
    aglngMotoTenpoCd = Request("hidMotoTenpoCd")    '振替元店舗CD
    agstrMotoTenpoNm = Request("hidMotoTenpoNm")    '振替元店舗名称
    aglngMotoBumonCd = Request("hidMotoBumonCd")    '振替元部門CD
    agstrMotoBumonNm = Request("hidMotoBumonNm")    '振替元部門名称
    aglngFurikaeKbn = Request("hidFuriKbn")         '振替区分

    aglngKamokuCd = Request("hidKamokuCd")			'科目CD
    agstrKamokuNm = Request("hidKamokuNm")			'科目名称

'' add-sta 2005/10/11 by H.Abe
	aglngKanriNumber = cfSetZero(Request("hidKanriNumber"))	'管理番号
'' add-end 2005/10/11 by H.Abe
end sub

function afChkShime()
'************************************************************************
'*  関数名　　: function afChkShime()
'*  版数　　　: 001
'*  機能概要　: 締チェック
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2005/04/06 Ver 002 配送センター対応  by toho大森
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL        'SQL
    Dim apstrWork       'ワーク

    afChkShime = false
    apstrSQL = "SELECT G_振替F.振替日"
	'H_発注FからG_入荷予定Fへ変更
'    apstrSQL = apstrSQL & " FROM H_発注F INNER JOIN G_振替F"
'    apstrSQL = apstrSQL & " ON (H_発注F.企業CD = G_振替F.企業CD"
'    apstrSQL = apstrSQL & " AND H_発注F.納品日 = G_振替F.納品日"
'    apstrSQL = apstrSQL & " AND H_発注F.発注日 = G_振替F.発注日"
'    apstrSQL = apstrSQL & " AND H_発注F.店舗CD = G_振替F.振替先店舗CD"
'    apstrSQL = apstrSQL & " AND H_発注F.部門CD = G_振替F.振替先部門CD"
'    apstrSQL = apstrSQL & " AND H_発注F.本部配送部門CD = G_振替F.振替元店舗CD"
'    apstrSQL = apstrSQL & " AND G_振替F.振替元部門CD = 0"
'    apstrSQL = apstrSQL & " AND H_発注F.企業食材CD = G_振替F.企業食材CD)"
'    apstrSQL = apstrSQL & " WHERE H_発注F.企業CD = " & aglngKigyoCd
'    apstrSQL = apstrSQL & " AND H_発注F.店舗CD = " & aglngSakiTenpoCd
'    apstrSQL = apstrSQL & " AND H_発注F.部門CD = " & aglngSakiBumonCd
'    apstrSQL = apstrSQL & " AND H_発注F.本部配送部門CD = " & aglngMotoTenpoCd
'    apstrSQL = apstrSQL & " AND H_発注F.納品日 = '" & agstrNouhinbi & "'"
    apstrSQL = apstrSQL & " FROM G_入荷予定F INNER JOIN G_振替F"
    apstrSQL = apstrSQL & " ON (G_入荷予定F.企業CD = G_振替F.企業CD"
    apstrSQL = apstrSQL & " AND G_入荷予定F.納品日 = G_振替F.納品日"
    apstrSQL = apstrSQL & " AND G_入荷予定F.発注日 = G_振替F.発注日"
    apstrSQL = apstrSQL & " AND G_入荷予定F.店舗CD = G_振替F.振替先店舗CD"
    apstrSQL = apstrSQL & " AND G_入荷予定F.部門CD = G_振替F.振替先部門CD"
    apstrSQL = apstrSQL & " AND G_入荷予定F.科目CD = G_振替F.科目CD"
    apstrSQL = apstrSQL & " AND G_入荷予定F.配送部門CD = G_振替F.振替元店舗CD"
    apstrSQL = apstrSQL & " AND G_振替F.振替元部門CD = 0"
    apstrSQL = apstrSQL & " AND G_入荷予定F.企業食材CD = G_振替F.企業食材CD)"
    apstrSQL = apstrSQL & " WHERE G_入荷予定F.企業CD = " & aglngKigyoCd
    apstrSQL = apstrSQL & " AND G_入荷予定F.店舗CD = " & aglngSakiTenpoCd
    apstrSQL = apstrSQL & " AND G_入荷予定F.部門CD = " & aglngSakiBumonCd
    apstrSQL = apstrSQL & " AND G_入荷予定F.科目CD = " & aglngKamokuCd
    apstrSQL = apstrSQL & " AND G_入荷予定F.配送部門CD = " & aglngMotoTenpoCd
    apstrSQL = apstrSQL & " AND G_入荷予定F.納品日 = '" & agstrNouhinbi & "'"

    select case cfGetSearchData(apstrSQL,apstrWork,true)
    case SQL_SUCCESS
        '確定済み
        aglngShimeFlg = "0"
        agstrFurikaebi = apstrWork
    case SQL_DATA_NONE
    case SQL_NG
		Call csOutputLogTxt(err.number, "afChkShime(default.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end select

    afChkShime = true
    
end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML()
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/12 Rev 5.10.11 新規作成 by 安倍
'************************************************************************
    Dim apstrMsg  'エラーメッセージ

    'エラー分別
    select case apintError
    case 99
        apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
    end select

    'HTML作成
%>
    <body> <!-- onload="asReloadCommandAsp('');" onunload="asWindowChk();"> -->
    <center>
    <table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
    <tr align="center">
        <td nowrap align="center"><font color="red"><strong><%=apstrMsg%></strong></font>
    </td></tr>
    </table>
    </center>

    </body>
    </html>
<%
end sub
%>
