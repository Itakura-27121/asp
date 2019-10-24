<!-- common.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : モジュールグローバル変数とモジュール共通関数のasp
'*  備考        : 
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 11.1.26  iOS対応 by 神田
'*              : Rev 11.8.9   Android端末対応 by 神田
'************************************************************************
Dim apUsingIntra            '社内情報交換ボタンの表示可否（True:表示）
Dim apUsingBBS              '掲示板ボタンの表示可否（True:表示）
Dim apUsingLogonHistory     'ログオン履歴ボタンの表示可否（True:表示）
Dim apUsingMyMenu           'マイメニュー設定ボタンの表示可否（True:表示）


Sub asTopErrorHTML(pErr)
'************************************************************************
'*  関数名      : Sub asTopErrorHTML()
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : pErr:メッセージCD
'*  備考        : 
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
%>
    <script language="JavaScript">
    <!--
    function afDATA_NONE_HTML()
    {
        top.location.href = "../top/error.asp?errorCd=<% = pErr %>";
    }
    -->
    </script>
    <body onload="afDATA_NONE_HTML();">
    </body>
</html>
<%
End Sub



function afSendPwChangeMail(vKigyoCd,vTenpoCd,vUserId)
'************************************************************************
'*  関数名      : Function afSendPwChangeMail()
'*  機能概要    : ユーザにメール送信（パスワード変更時）
'*  引数        : ByVal vKigyoCd : 企業CD(IN)
'*              : ByVal vTenpoCd : 店舗CD(IN)
'*              : ByVal vUserId  : ユーザID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
Dim xSql
Dim xUserData()
Dim xUserDataCnt
Dim xSubject
Dim xBody
Dim xResult
Dim objBASP
    
    afSendPwChangeMail = false 
    
    xSql = "SELECT 企業名称,店舗名称,ﾕｰｻﾞID,ﾕｰｻﾞ名,ﾒｰﾙｱﾄﾞﾚｽ"
    xSql = xSql & " FROM M_ユーザ "
    xSql = xSql & " WHERE 企業CD=" & vKigyoCd
    xSql = xSql & "   AND 店舗CD=" & vTenpoCd
    xSql = xSql & "   AND ﾕｰｻﾞID='" & vUserId & "'"
    
    select case cfMkArraySearchData(xSql,xUserDataCnt,xUserData,false)
    case SQL_NG
        call csOutputLogTxt(err.number, "afSendPwChangeMail(common.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        exit function
    case SQL_DATA_NONE
        exit function
    case SQL_SUCCESS
    end select
    
    if xUserData(4,0) = "" then
        afSendPwChangeMail = true
        exit function
    end if
    
    xSubject = "【ASPIT】アスピットポータル　ログオンパスワード変更のお知らせ"
    
    xBody = ""
    xBody = xBody & "************************************************************************" & vbCrlf
    xBody = xBody & " このメールは、ASPITポータル画面よりASPIT管理者様へ自動で送信されています" & vbCrlf
    xBody = xBody & "************************************************************************" & vbCrlf
    xBody = xBody & vbCrlf
    xBody = xBody & vbCrlf
    xBody = xBody & cfSetDatetime() & "  パスワードが変更されました。" & vbCrlf
    xBody = xBody & vbCrlf
    xBody = xBody & "【会員様情報】" & vbCrlf
    xBody = xBody & "（企業）　　　" & xUserData(0,0) & vbCrlf
    xBody = xBody & "（店舗）　　　" & xUserData(1,0) & vbCrlf
    xBody = xBody & "（会員コード）" & xUserData(2,0) & vbCrlf
    xBody = xBody & "（ユーザ名）　" & xUserData(3,0) & vbCrlf
    xBody = xBody & vbCrlf
    xBody = xBody & vbCrlf
    xBody = xBody & "************************************************************************" & vbCrlf
    xBody = xBody & " このメールに心当たりのない場合やご不明な点がある場合は、お手数ですが" & vbCrlf    
    xBody = xBody & " ASPIT管理者<" & GCON_ADDRESS_ASPITADMIN & ">までご連絡ください。" & vbCrlf    
    xBody = xBody & "************************************************************************" & vbCrlf 
    
    'メール送信（BASP使用）
    Set objBASP = Server.CreateObject("BASP21")
    
    xResult = objBASP.SendMail(GCON_MAILSERVER,  xUserData(4,0) & vbTab & "reply-to" & vbTab & GCON_ADDRESS_REPLYTO, _
                               GCON_ADDRESS_FROM, xSubject, xBody,"")
    xResult = objBASP.Result
    
    if xResult < 0 then
        exit function 
    end if
    
afSendPwChangeMail = true

End function



function afCheckUsingMyMenu()
'************************************************************************
'*  関数名      : Function afCheckUsingMyMenu()
'*  機能概要    : ユーザにメール送信（パスワード変更時）
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 11.1.26  iOS対応 by 神田
'*              : Rev 11.8.9   Android端末対応 by 神田
'************************************************************************
Dim xIdx
Dim xSql
Dim xTemp
    
    afCheckUsingMyMenu = false
    apUsingMyMenu = true
    
    '使用ﾃﾞﾊﾞｲｽによって使用可/不可をｾｯﾄ
    If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
        'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝはﾏｲﾒﾆｭｰ非表示
        apUsingMyMenu = false
    Else
        'PC端末
        xSql = "select ﾏｲﾒﾆｭｰ使用区分 from M_ユーザ "
        xSql = xSql & " where 企業CD= " & SESSION("ComCd")
        xSql = xSql & "   and 店舗CD= " & SESSION("BrcCd")
        xSql = xSql & "   and ﾕｰｻﾞID= '" & SESSION("LogonId") & "'"
        xSql = xSql & "   and ﾏｲﾒﾆｭｰ使用区分 <>1 " '0:使用する 1:使用しない 3:本部統制ﾒﾆｭｰ
        select case  cfGetSearchData(xSql,xTemp,false)
        case SQL_DATA_NONE 'データ無し
            apUsingMyMenu = false    'マイメニューを表示しない
        case SQL_NG        '異常終了
            call csOutputLogTxt(err.number, "afCheckUsingLogonHistory(common.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            call asTopErrorHTML(99)
            exit function
        end select
    End If
    
    afCheckUsingMyMenu = true
    
end function


function afCheckUsingBBS()
'************************************************************************
'*  関数名      : Function afCheckUsingBBS()
'*  機能概要    : BBSボタンの表示判定
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 10.3.24  スーパーバイザー機能対応 by 鈴木
'************************************************************************
    Dim xIdx
    Dim xSql
    Dim xTemp
    
    afCheckUsingBBS = false
    apUsingBBS = true
    
    select case trim(session("ComType"))
    case CON_ASPIT 'ASPIT管理者
        apUsingBBS = true
        
    case CON_SIIRE '仕入先
        xSql = "select M_企業仕入先.企業CD from M_企業仕入先 "
        xSql = xSql & " INNER JOIN M_企業選択"
        xSql = xSql & "  ON  M_企業仕入先.企業CD=M_企業選択.企業CD"
        xSql = xSql & "  AND M_企業仕入先.仕入先CD=M_企業選択.仕入先CD"
        xSql = xSql & " where M_企業仕入先.仕入先CD= " & SESSION("ComCd")
        xSql = xSql & " UNION"
        xSql = xSql & " select 関連仕入先CD from M_ﾒｰｶｰ仕入先 "
        xSql = xSql & " where 関連仕入先CD= " & SESSION("ComCd")
        
        select case  cfGetSearchData(xSql,xTemp,false)
        case SQL_DATA_NONE 'データ無し
            apUsingBBS = false    '掲示板を表示しない
        case SQL_NG        '異常終了
            call csOutputLogTxt(err.number, "afCheckUsingBBS(common.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            call asTopErrorHTML(99)
            exit function
        end select
        
    case CON_HONBU '企業（本部）
        
        xSql = "select M_企業仕入先.企業CD from M_企業仕入先 "
        xSql = xSql & " INNER JOIN M_企業選択"
        xSql = xSql & "  ON  M_企業仕入先.企業CD=M_企業選択.企業CD"
        xSql = xSql & "  AND M_企業仕入先.仕入先CD=M_企業選択.仕入先CD"
        xSql = xSql & " where M_企業仕入先.企業CD= " & SESSION("ComCd")
        xSql = xSql & " UNION"
        xSql = xSql & " select 企業CD from M_店舗"
        xSql = xSql & " where (FCｵｰﾅｰ企業CD=" & SESSION("ComCd") & " OR FCｻﾞｰ企業CD=" & SESSION("ComCd") & ")"
        xSql = xSql & "      or (企業CD=" & SESSION("ComCd") & " and (FCｵｰﾅｰ企業CD<>0 OR FCｻﾞｰ企業CD<>0))"
        
        select case  cfGetSearchData(xSql,xTemp,false)
        case SQL_DATA_NONE 'データ無し
            apUsingBBS = false    '掲示板を表示しない
        case SQL_NG        '異常終了
            call csOutputLogTxt(err.number, "afCheckUsingBBS(common.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            call asTopErrorHTML(99)
            exit function
        end select
        
    case CON_TENPO '企業（店舗）
        
        xSql = "select M_企業仕入先.企業CD from M_企業仕入先 "
        xSql = xSql & " INNER JOIN M_企業選択"
        xSql = xSql & "  ON  M_企業仕入先.企業CD=M_企業選択.企業CD"
        xSql = xSql & "  AND M_企業仕入先.仕入先CD=M_企業選択.仕入先CD"
        xSql = xSql & " where M_企業仕入先.企業CD= " & SESSION("ComCd")
        
        select case  cfGetSearchData(xSql,xTemp,false)
        case SQL_DATA_NONE 'データ無し
            apUsingBBS = false    '掲示板を表示しない
        case SQL_NG        '異常終了
            call csOutputLogTxt(err.number, "afCheckUsingBBS(common.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            call asTopErrorHTML(99)
            exit function
        end select
        
    case CON_MAKERKBN 'メーカー
        
        xSql = "select AspitﾒｰｶｰCD from M_ﾒｰｶｰ仕入先 "
        xSql = xSql & " where AspitﾒｰｶｰCD= " & SESSION("ComCd")
        
        select case  cfGetSearchData(xSql,xTemp,false)
        case SQL_DATA_NONE 'データ無し
            apUsingBBS = false    '掲示板を表示しない
        case SQL_NG        '異常終了
            call csOutputLogTxt(err.number, "afCheckUsingBBS(common.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            call asTopErrorHTML(99)
            exit function
        end select
        
    Case CON_SV 'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ
        apUsingBBS = False
        
    end select
    
    
    afCheckUsingBBS = true

end function


function afCheckUsingLogonHistory()
'************************************************************************
'*  関数名      : Function afCheckUsingLogonHistory()
'*  機能概要    : ログオン履歴ボタンの表示判定
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
Dim xIdx
Dim xSql
Dim xTemp
    
    afCheckUsingLogonHistory = false
    apUsingLogonHistory = true
    
    
    xSql = "select ﾛｸﾞｲﾝ履歴使用区分 from M_ユーザ "
    xSql = xSql & " where 企業CD= " & SESSION("ComCd")
    xSql = xSql & "   and 店舗CD= " & SESSION("BrcCd")
    xSql = xSql & "   and ﾕｰｻﾞID= '" & SESSION("LogonId") & "'"
    xSql = xSql & "   and ﾛｸﾞｲﾝ履歴使用区分=0" '0:使用する 1:使用しない
    
    select case  cfGetSearchData(xSql,xTemp,false)
    case SQL_DATA_NONE 'データ無し
        apUsingLogonHistory = false    'ﾛｸﾞｲﾝ履歴を表示しない
    case SQL_NG        '異常終了
        call csOutputLogTxt(err.number, "afCheckUsingLogonHistory(common.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        call asTopErrorHTML(99)
        exit function
    end select
    
    
    afCheckUsingLogonHistory = true
    
end function


function afCheckKobetsuMenu(rReturnUrl)
'************************************************************************
'*  関数名      : Function afCheckKobetsuMenu()
'*  機能概要    : マイメニュー設定の表示判定
'*  引数        : ByRef rReturnUrl : 結果URL(OUT)
'*              :   ""     : 個別ﾒﾆｭｰ無し
'*              :   ""以外 : 個別ﾒﾆｭｰ有り（ﾛｸﾞｲﾝ画面のURL）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
Dim xIdx
Dim xSql
Dim xTemp
    
    afCheckKobetsuMenu = false
    
    
    xSql = "SELECT APPLICATION_PORTAL"
    xSql = xSql & "  FROM M_個別ﾒﾆｭｰ"
    xSql = xSql & " WHERE (    企業CD = " & Session("ComCD")
    xSql = xSql & "        AND ﾕｰｻﾞID ='" & Session("LogonID") & "'"
    xSql = xSql & "       )"
    xSql = xSql & "    OR (    企業CD = " & Session("ComCD")
    xSql = xSql & "        AND ﾕｰｻﾞID = '0'"
    xSql = xSql & "       )"
    xSql = xSql & " ORDER BY ﾕｰｻﾞID"
    'SQL実行
    
    select case  cfGetSearchData(xSql,xTemp,false)
    case SQL_DATA_NONE 'データ無し
        rReturnUrl = ""
    case SQL_SUCCESS
        rReturnUrl = trim(xTemp)
    case SQL_NG        '異常終了
        call csOutputLogTxt(err.number, "afCheckKobetsuMenu(category.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        call asTopErrorHTML(99)
        exit function
    end select
    
    
    afCheckKobetsuMenu = true
    
end function
%>
