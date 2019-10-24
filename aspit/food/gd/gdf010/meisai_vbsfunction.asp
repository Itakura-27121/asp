<!-- meisai_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.7.23 新規作成 by 藤本
'************************************************************************

Const P_CON_MENU_NUMBER_SEIKYU = 5   'ﾒﾆｭｰ管理の"請求"モジュールの番号

Const P_CON_MSG_CODE_KIGYO_CODE_DELETED       = 1           '企業コード○○は、他のユーザによりデータが削除されています
Const P_CON_MSG_CODE_UPDATE_COMPLETE          = 6           '更新が終了しました
Const P_CON_MSG_CODE_KIGYO_CODE_DUPLICATED    = 7           '企業コード ○○は登録済みです
Const P_CON_MSG_CODE_NOT_EXIST_GINKO          = 8           '銀行マスタが登録されていません
Const P_CON_MSG_CODE_NOT_EXIST_GINKO_SHITEN   = 9           '銀行支店マスタが登録されていません
Const P_CON_MSG_CODE_UPDATE_NG_ASPITINFO      = 10          '更新が終了しました　お知らせテーブルへの登録は出来ませんでした
Const P_CON_MSG_CODE_UPDATE_NG_ASPITINFO_USER = 11          '更新が終了しました　ユーザが存在しないため、お知らせ登録処理は行われませんでした
Const P_CON_MSG_CODE_UPDATE_COMPLETE_SEIKYU   = 12          '請求書発行モジュールの設定が完了しました
Const P_CON_MSG_CODE_ERR                      = 99          'データベースエラー(管理者に問い合わせてください)

Const P_CON_PHASE_MEISAI_HYOJI      = "0"
Const P_CON_PHASE_UPD_CANCEL        = "1"
Const P_CON_PHASE_SHINSEI_HANEI     = "2"
Const P_CON_PHASE_UPD_COMPLETE      = "9"
Const P_CON_PHASE_SEIKYU_MODULE_ADD = "10"

'明細画面種
Const P_CON_MEISAI_NORMAL         = 0     '通常明細画面(企業・仕入先・メーカー単位)
Const P_CON_MEISAI_POPUP_KOBETU   = 1     'ポップアップの明細画面(店舗・営業所単位)

Dim agarrUserTblData()		'請求書モジュール追加対象ﾕｰｻﾞﾃﾞｰﾀ
Dim aglngUserTotalCnt		'請求書モジュール追加対象ﾕｰｻﾞﾃﾞｰﾀ総数

Dim apintGetSeikyuAddUserDataKubun         '請求モジュール追加対象のﾕｰｻﾞﾃﾞｰﾀ取得の際のSQL区分


Function afGetUserData(ByVal vKigyoKubun , ByVal vMeisaiKubun , vDBConnectedFlg )
'************************************************************************
'*  関数名　　: afGetUserData()
'*  機能概要　: 更新後に表示される請求書モジュール追加の対象ﾕｰｻﾞのリストを取得
'*  引数　　　: vKigyoKubun : 企業区分(検索の条件で指定する表示条件[企業か取引先かメーカーか]の判別)
'*            : vMeisaiKubun : 明細区分(meisai.aspからの呼び出しか、popmeisai.aspからの呼び出しかの区分)
'*            : vDBConnectedFlg : DB接続ﾌﾗｸﾞ(True=データベース接続解除あり, False=なし)
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　:
'*  更新履歴　: Rev 15.7.22 新規作成 by 藤本
'************************************************************************
Dim xStr
    afGetUserData = False

    xStr = ""
	xStr = xStr & " SELECT CASE WHEN [M_ﾒﾆｭｰ管理].[ﾕｰｻﾞID] IS NULL THEN 0 ELSE 1 END AS [選択ﾌﾗｸﾞ] "
	xStr = xStr & "       ,[M_ﾕｰｻﾞ].[ﾕｰｻﾞID] "
	xStr = xStr & "       ,ISNULL([M_ﾕｰｻﾞ].[ﾕｰｻﾞ名],'') AS ﾕｰｻﾞ名 "
	xStr = xStr & "       ,[M_ﾕｰｻﾞ].[店舗CD] "
	xStr = xStr & "       ,ISNULL([M_ﾕｰｻﾞ].[店舗名称],'') AS 店舗名称 "
	xStr = xStr & " FROM [M_ﾕｰｻﾞ] "
    xStr = xStr & " LEFT JOIN [M_ﾒﾆｭｰ管理] "
    xStr = xStr & "        ON [M_ﾒﾆｭｰ管理].[企業CD] = [M_ﾕｰｻﾞ].[企業CD] "
    xStr = xStr & "       AND [M_ﾒﾆｭｰ管理].[ﾕｰｻﾞID] = [M_ﾕｰｻﾞ].[ﾕｰｻﾞID] "
    xStr = xStr & "       AND [M_ﾒﾆｭｰ管理].[ﾒﾆｭｰ番号] = " & P_CON_MENU_NUMBER_SEIKYU
	xStr = xStr & " WHERE [M_ﾕｰｻﾞ].[企業CD] =  " & aglngKigyoCd
    xStr = xStr & "   AND ( [M_ﾕｰｻﾞ].[利用者区分] = " & vKigyoKubun
    If vMeisaiKubun = P_CON_MEISAI_POPUP_KOBETU AND CStr(vKigyoKubun) = CON_HONBU Then
        xStr = xStr & " OR [M_ﾕｰｻﾞ].[店舗CD] = " & aglngTenpoCd
    End If
    xStr = xStr & " ) "
    xStr = xStr & " ORDER BY [M_ﾕｰｻﾞ].[店舗CD] "
    xStr = xStr & "         ,[M_ﾕｰｻﾞ].[ﾕｰｻﾞID] "
	
	'ﾕｰｻﾞﾃﾞｰﾀの取得
    apintGetSeikyuAddUserDataKubun = cfMkArraySearchData(xStr,aglngUserTotalCnt,agarrUserTblData,vDBConnectedFlg)
	select case apintGetSeikyuAddUserDataKubun
    case SQL_DATA_NONE
	case SQL_NG
	'エラー時
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
        Exit Function
	case else

	end select

    afGetUserData = True

End Function



Sub asWriteHTML_SeikyushoModuleAddUser(ByVal vKigyoKubun)
'************************************************************************
'*  関数名　　: asWriteHTML_SeikyushoModuleAddUser()
'*  機能概要　: 請求書発行モジュールを追加するユーザを選択する部分のHTMLを出力
'*  引数　　　: vKigyoKubun : 企業区分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 15.07.22 新規作成 by 藤本
'************************************************************************
Dim xIdx
Dim xstrDisabled
Dim xstrChecked
Dim xstrUserName
Dim xstrTenpoOrEigyoshoCode
Dim xstrTenpoOrEigyoshoName
%>
<form action="meisai.asp" method="post" id="frmUser" name="frmUser" target="_self" onsubmit="return false;">
<table>
    <tr height="50px" style="vertical-align:top">
        <td width="560px">続けて請求書発行モジュールを追加する場合、以下ユーザから対象を選択して追加を実行してください</td>
    </tr>
    <tr height="35px">
        <td>
            <input type="button" value="全選択"     style="HEIGHT: 25px; WIDTH: 70px" id="btnAllSelect"    name="btnAllSelect" onclick="csZensentaku(true);" >
			<input type="button" value="全選択解除" style="HEIGHT: 25px; WIDTH: 90px" id="btnAllNotSelect" name="btnAllNotSelect" onclick="csZensentaku(false);">
        </td>
    </tr>
</table>
<table border="1" cellspacing="0" cellpadding="0" align="center" height="27px">
    <tr height="27px">
        <td width="50px"  align="center" bgcolor="<%= GD_TABLE_TITLE %>"><span style="color:white;">選択</span></td>
        <td width="100px" align="center" bgcolor="<%= GD_TABLE_TITLE %>"><span style="color:white;">ﾕｰｻﾞID</span></td>
        <td width="150px" align="center" bgcolor="<%= GD_TABLE_TITLE %>"><span style="color:white;">ﾕｰｻﾞ名</span></td>
        <% Select Case CStr(vKigyoKubun)
           Case CON_HONBU %>
            <td width="100px" align="center" bgcolor="<%= GD_TABLE_TITLE %>"><span style="color:white;">店舗CD</span></td>
            <td width="150px" align="center" bgcolor="<%= GD_TABLE_TITLE %>"><span style="color:white;">店舗名</span></td>
        <% Case CON_SIIRE %>
            <td width="100px" align="center" bgcolor="<%= GD_TABLE_TITLE %>"><span style="color:white;">営業所CD</span></td>
            <td width="150px" align="center" bgcolor="<%= GD_TABLE_TITLE %>"><span style="color:white;">営業所名</span></td>
        <% End Select %>
    </tr>
    <% For xIdx = 0 to aglngUserTotalCnt - 1
        xstrDisabled=""
        xstrChecked=""
        xstrUserName="&nbsp;"               '半角スペースで初期化
        xstrTenpoOrEigyoshoCode="&nbsp;"
        xstrTenpoOrEigyoshoName="&nbsp;"

        If CDbl(agarrUserTblData(0,xIdx)) = 1 Then
            xstrDisabled = " disabled "
            xstrChecked = " checked "
        End If

        'ユーザー名
        If CStr(agarrUserTblData(2,xIdx)) <> "" Then
            xstrUserName = CStr(agarrUserTblData(2,xIdx))
        End If

        '店舗コード、または、営業所コード
        If CStr(agarrUserTblData(3,xIdx)) <> "0" Then
            xstrTenpoOrEigyoshoCode = CStr(agarrUserTblData(3,xIdx))
        End If

        '店舗名、または、営業所名
        If CStr(agarrUserTblData(3,xIdx)) <> "0" AND CStr(agarrUserTblData(4,xIdx)) <> "" Then
            xstrTenpoOrEigyoshoName = CStr(agarrUserTblData(4,xIdx))
        End If
    %>
        <tr height="27px">
            <td width="50px"  align="center" bgcolor="<%= GD_TABLE_FIELD %>">
                <input type="checkbox" id="chkSelectUserId_<% = xIdx %>" name="chkSelectUserId" class="chkSelectUserId" value="<%=agarrUserTblData(1,xIdx) %>" <% = xstrDisabled %> <% = xstrChecked %> />
            </td>
            <td width="100px" align="center" bgcolor="<%= GD_TABLE_FIELD %>"><% = CStr(agarrUserTblData(1,xIdx))  %></td>
            <td width="150px" align="center" bgcolor="<%= GD_TABLE_FIELD %>"><% = xstrUserName  %></td>
            <% Select Case CStr(vKigyoKubun)
               Case CON_HONBU , CON_SIIRE %>
                <td width="100px" align="center" bgcolor="<%= GD_TABLE_FIELD %>"><% = xstrTenpoOrEigyoshoCode  %></td>
                <td width="150px" align="center" bgcolor="<%= GD_TABLE_FIELD %>"><% = xstrTenpoOrEigyoshoName  %></td>
            <% End Select %>
        </tr>
    <% Next %>
</table>
<table>
    <tr height="35px">
        <td align="right" width="560px">
            <input type="button" value="更新" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" onclick="asSubmit_frmUser()" id="btnKoushin">
        </td>
    </tr>
</table>
<input type="hidden" name="hidPhase" value="<% = P_CON_PHASE_SEIKYU_MODULE_ADD %>">
<input type="hidden" name="hidrdoKbn" value="<%= vKigyoKubun %>">
<input type="hidden" name="txtKigyoCd" value="<%= aglngKigyoCd %>">
</form>
<%
End Sub




Sub asZensentaku_JavaScriptFunction()
'************************************************************************
'*  関数名　　: Sub asZensentaku_JavaScriptFunction() 
'*  機能概要　: 全選択・全選択解除の制御を行うJavaScriptのFunctionを出力
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 15.7.22 新規作成 by 藤本
'************************************************************************
%>
function csZensentaku(bMode)
{
    var chkSelect = document.getElementsByName("chkSelectUserId");
    var jIdx;
    for (jIdx=0; jIdx< chkSelect.length;jIdx++){
        if(chkSelect[jIdx].disabled == false ){
            chkSelect[jIdx].checked=bMode;
        }
    }
}
<%
End Sub


Sub asSubmit_frmUser_JavaScriptFunction()
'************************************************************************
'*  関数名　　: Sub asSubmit_frmUser_JavaScriptFunction() 
'*  機能概要　: 対象ﾕｰｻﾞ情報の送信を行うJavaScriptのFunctionを出力
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 15.7.22 新規作成 by 藤本
'************************************************************************
%>
function asSubmit_frmUser()
{
    <%'チェックの選択チェック(1つもチェックされていない場合はﾒｯｾｰｼﾞ) '%>
    var chkSelect = document.getElementsByName("chkSelectUserId");
    var chkSelect_Checked_ExistFlg = false;
    for (var xIdx=0; xIdx< chkSelect.length;xIdx++){
        if( chkSelect[xIdx].checked==true ){
            chkSelect_Checked_ExistFlg = true;
            break;
        }
    }
    if( chkSelect_Checked_ExistFlg == false ){
        if( !confirm("ﾕｰｻﾞが選択されていませんがよろしいですか？")){
            return false;
        }
    }

    frmUser.submit();
}
<%
End Sub



Function afModuleAddMain()
'************************************************************************
'*  関数名　　: Sub asModuleAddMain() 
'*  機能概要　: 請求モジュール追加の本処理
'*  引数　　　: 無し
'*  戻り値　　: True : 成功 , False : 失敗
'*  備考　　　:
'*  更新履歴　: Rev 15.7.22 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xCnt
    Dim xIdx
    Dim xChkUserCount

    afModuleAddMain = False

    'データベース接続
	if not(cfConnectDatabase) then
		Exit Function
	end if

    'チェックボックスが活性でかつチェックされているUserIdがRequest("chkSelectUserId")に入っているので、そのカウントを取得し、ループする
    xChkUserCount = Request("chkSelectUserId").Count
    If xChkUserCount > 0 Then
        '*** ﾃﾞｰﾀ登録 ***
	    xSql = ""
	    xSql = xSql & " INSERT INTO M_ﾒﾆｭｰ管理 "
        xSql = xSql & " ( 企業CD "
        xSql = xSql & "  ,ﾕｰｻﾞID "
        xSql = xSql & "  ,ﾒﾆｭｰ番号 "
        xSql = xSql & "  ,更新ﾕｰｻﾞID "
        xSql = xSql & "  ,更新日付 "
        xSql = xSql & " ) "
        xSql = xSql & " SELECT "
        xSql = xSql & "   企業CD "
        xSql = xSql & "  ,ﾕｰｻﾞID "
        xSql = xSql & "  ," & P_CON_MENU_NUMBER_SEIKYU & " AS ﾒﾆｭｰ番号 "
        xSql = xSql & "  ," & "'" & aglngUserCd & "'" & " AS 更新ﾕｰｻﾞID "
        xSql = xSql & "  ," & "'" & cfSetDatetime() & "'" & " AS 更新日付 "
        xSql = xSql & " FROM M_ﾕｰｻﾞ "
	    xSql = xSql & " WHERE 企業CD   = "  & aglngKigyoCd
        xSql = xSql & "   AND ﾕｰｻﾞID IN ( "
        For xIdx = 1 to xChkUserCount
            If xIdx <> 1 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "'" & Trim(Request("chkSelectUserId")(xIdx)) & "'"
        Next
        xSql = xSql & "   )"
        '※請求書発行モジュール設定欄描画後に[M_ﾒﾆｭｰ管理]が更新された場合に対応
        xSql = xSql & "   AND NOT EXISTS ( "
        xSql = xSql & "            SELECT * "
        xSql = xSql & "            FROM M_ﾒﾆｭｰ管理 "
        xSql = xSql & "            WHERE M_ﾒﾆｭｰ管理.企業CD = M_ﾕｰｻﾞ.企業CD "
        xSql = xSql & "              AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = M_ﾕｰｻﾞ.ﾕｰｻﾞID "
        xSql = xSql & "              AND M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 = " & P_CON_MENU_NUMBER_SEIKYU
        xSql = xSql & "   ) "

	    objConn.Execute xSql,xCnt
	    If err<>0 Then
	    'ｴﾗｰ時
	        Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSql, "Error", "gdf010")
	        Call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	        Exit Function
	    Else
	        Call csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	    End If
    End If

    call cfCloseDatabase

    afModuleAddMain = True
End Function

%>
