Imports System.Data.SqlClient

Public Class Ticket

    Public Shared Sub SendTicket(ByVal Titulo As String, ByVal ex As Exception)
        SendNotification("WSVALIDADOR 2.0", Titulo, ex)
    End Sub

    Public Shared Sub SendTicketDetalle(ByVal Titulo As String, ByVal ex As String)
        SendNotification("WSVALIDADOR 2.0", Titulo, ex)
    End Sub

    Public Shared Sub SendNotification(ByVal Sistema As String, ByVal Titulo As String, ByVal Excep As Exception)
        Dim errorMessage As String = ""
        Dim noLines As Int16 = 100
        Dim strace As System.Diagnostics.StackTrace
        Dim mailMsg As New System.Net.Mail.MailMessage
        Dim smtp As New System.Net.Mail.SmtpClient
        Dim IPs() As System.Net.IPAddress

        Try
            strace = New System.Diagnostics.StackTrace(Excep, True)
            With System.Net.Dns.GetHostEntry(System.Net.Dns.GetHostName())
                IPs = .AddressList
            End With

            errorMessage &= New String("-", noLines) & vbCrLf
            errorMessage &= "SISTEMA: " & Sistema & vbCrLf
            errorMessage &= "TITULO: ERROR TECNICO-" & Titulo & vbCrLf

            Try
                errorMessage &= "No. LINEA: " & strace.GetFrame(0).GetFileLineNumber() & vbCrLf
            Catch ex As Exception
            End Try
            errorMessage &= New String("-", noLines) & vbCrLf
            errorMessage &= "TIPO: " & Excep.GetType.Name & vbCrLf & vbCrLf

            If Excep.GetType.Name = "SqlException" Then
                For noExceps As Int32 = 0 To CType(Excep, SqlException).Errors.Count - 1
                    errorMessage &= "Index #" & noExceps.ToString() & vbCrLf
                    errorMessage &= "Message: " & CType(Excep, SqlException).Errors(noExceps).Message & vbCrLf
                    errorMessage &= "Number: " & CType(Excep, SqlException).Errors(noExceps).Number & vbCrLf
                    errorMessage &= "LineNumber: " & CType(Excep, SqlException).Errors(noExceps).LineNumber & vbCrLf
                    errorMessage &= "Source: " & CType(Excep, SqlException).Errors(noExceps).Source & vbCrLf
                    errorMessage &= "Procedure: " & CType(Excep, SqlException).Errors(noExceps).Procedure & vbCrLf
                    errorMessage &= "Texto: " & CType(Excep, SqlException).Errors(noExceps).ToString & vbCrLf
                    errorMessage &= vbCrLf & vbCrLf
                Next noExceps
                errorMessage &= Excep.ToString & vbCrLf
            Else
                errorMessage &= "Message: " & Excep.Message & vbCrLf
                errorMessage &= "Tipo: " & Excep.GetType.Name & vbCrLf
                errorMessage &= "Source: " & Excep.Source & vbCrLf
                errorMessage &= "Texto: " & Excep.ToString & vbCrLf
            End If
            errorMessage &= New String("-", noLines) & vbCrLf

            mailMsg.From = New System.Net.Mail.MailAddress("errores@endorse.mx")
            mailMsg.To.Add(New System.Net.Mail.MailAddress("errores@endorse.mx"))
            mailMsg.Subject = "[" & Sistema & "] TICKET #" & Guid.NewGuid.ToString
            mailMsg.Body = errorMessage
            smtp.Host = "mail.endorse.mx"
            smtp.Port = 587
            smtp.DeliveryMethod = Net.Mail.SmtpDeliveryMethod.Network
            smtp.Credentials = New System.Net.NetworkCredential("errores@endorse.mx", "K1$DI6!bGxA^")
            smtp.Send(mailMsg)
        Catch ex As Exception
        End Try
    End Sub

    Public Shared Sub SendNotification(ByVal Sistema As String, ByVal Titulo As String, ByVal detalle As String)
        Dim errorMessage As String = ""
        Dim noLines As Int16 = 100

        Dim mailMsg As New System.Net.Mail.MailMessage
        Dim smtp As New System.Net.Mail.SmtpClient
        Dim IPs() As System.Net.IPAddress

        Try

            With System.Net.Dns.GetHostEntry(System.Net.Dns.GetHostName())
                IPs = .AddressList
            End With

            errorMessage &= New String("-", noLines) & vbCrLf
            errorMessage &= "SISTEMA: " & Sistema & vbCrLf
            errorMessage &= "TITULO: ERROR TECNICO-" & Titulo & vbCrLf

            
            errorMessage &= New String("-", noLines) & vbCrLf
            errorMessage &= "XML: " & detalle & vbCrLf & vbCrLf

          
            errorMessage &= New String("-", noLines) & vbCrLf

            mailMsg.From = New System.Net.Mail.MailAddress("errores@endorse.mx")
            mailMsg.To.Add(New System.Net.Mail.MailAddress("errores@endorse.mx"))
            mailMsg.Subject = "[" & Sistema & "] TICKET #" & Guid.NewGuid.ToString
            mailMsg.Body = errorMessage
            smtp.Host = "mail.endorse.mx"
            smtp.Port = 587
            smtp.DeliveryMethod = Net.Mail.SmtpDeliveryMethod.Network
            smtp.Credentials = New System.Net.NetworkCredential("errores@endorse.mx", "K1$DI6!bGxA^")
            smtp.Send(mailMsg)
        Catch ex As Exception
        End Try
    End Sub

End Class

