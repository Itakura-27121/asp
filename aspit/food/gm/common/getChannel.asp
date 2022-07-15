<!-- Rev 22.7.15 getChannel.asp -->
<%
'************************************************************************
'*  モジュール名    : vbScript汎用関数(gm用)
'*  機能概要        :
'*  備考            :
'*  更新履歴        : Rev 22.7.15  新規作成 by 白水
'************************************************************************

Function cfGetHanbaichData()
'************************************************************************
'*  関数名　　: cfGetHanbaichData
'*  版数　　　: 001
'*  機能概要　: M_販売チャネル　データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: SQL_SUCCESS:成功 、SQL_NG:失敗
'*  更新履歴　: Rev 22.7.14 版数を001とする  by 白水
'************************************************************************

    Dim xStr				'SQL文

	cfGetHanbaichData = SQL_NG
	
	'SQL文
	xStr = "SELECT 販売チャネルCD,販売チャネル名称 FROM M_販売チャネル with(nolock) WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " ORDER BY 販売チャネルCD"

	'SQL実行
	Select Case cfMkArraySearchData(xStr,agintHanbaichTotalData,agstrHanbaichData,True)
	Case SQL_NG
    	call csOutputLogTxt(Err.Number, "cfGetHanbaichData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf280")
		call asDisplayMsg(99)
		Exit Function
	End Select

    cfGetHanbaichData = SQL_SUCCESS

End Function   
%>