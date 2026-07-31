Attribute VB_Name = "stampe"
Public Sub stampa_Clienti()
On Error GoTo errore
Dim testata, stringa As String
Open App.Path & "\clienti.dat" For Output Access Write As #1
Print #1, "Stampa Elenco Clienti ", Now
Print #1,
testata = Left("Rag. Soc. " & Space(20), 20) & Left("Indirizzo " & Space(20), 20) & Left("Città " & Space(20), 20) & Left("Telefono " & Space(10), 10) & Left("E - Mail " & Space(20), 20)
Print #1, testata
If deDistribuzioni.rsqryClienti.State = adStateOpen Then
   deDistribuzioni.rsqryClienti.Close
   deDistribuzioni.rsqryClienti.Open
Else
   deDistribuzioni.rsqryClienti.Open
End If

deDistribuzioni.rsqryClienti.MoveFirst
Do While deDistribuzioni.rsqryClienti.EOF = False
         stringa = Left(deDistribuzioni.rsqryClienti.Fields!ragSocCliente & Space(20), 20)
         stringa = stringa & Left(deDistribuzioni.rsqryClienti.Fields!indirizzo & Space(20), 20)
         stringa = stringa & Left(deDistribuzioni.rsqryClienti.Fields!citta & Space(20), 20)
         stringa = stringa & Left(deDistribuzioni.rsqryClienti.Fields!telefono & Space(20), 20)
         stringa = stringa & Left(deDistribuzioni.rsqryClienti.Fields!e_mail & Space(20), 20)
         Print #1, stringa
         deDistribuzioni.rsqryClienti.MoveNext
         
         
Loop
Close #1
deDistribuzioni.rsqryClienti.MoveFirst
MsgBox "Il contenuto dei clienti è disponibile nel file '" & App.Path & "\Clienti.dat'", vbInformation, "Stampa clienti"




Exit Sub
errore:
  MsgBox Err.Description
End Sub
Public Sub stampa_Depositi()
On Error GoTo errore
 Dim depositi As New ADODB.Recordset
                    Dim contatore As Integer
                    contatore = contatore + 1
                    
                    Dim testata, stringa As String
                    Open App.Path & "\depositi" & Val(contatore) & ".dat" For Output Access Write As #1
                    
                    Print #1, "Stampa Elenco Depositi ", Now
                    Print #1,
                    testata = Left("Indirizzo " & Space(16), 16) & Left("Città" & Space(10), 10) & Left("Telefono" & Space(16), 16) & Left("Giac. Min. " & Space(10), 10) & Left("Tipo Merce " & Space(16), 16) & Left("Giacenza Attuale" & Space(16), 16)
                    
                    Print #1, testata
                    depositi.Open "Select * from depositi", deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
                      
                    depositi.MoveFirst
                       Do While depositi.EOF = False
                          stringa = Left(depositi!indDeposito & Space(16), 16)
                          stringa = stringa & Left(depositi!citta & Space(10), 10)
                          stringa = stringa & Left(depositi!telefono & Space(16), 16)
                          stringa = stringa & Left(depositi!giacMin & Space(10), 10)
                          stringa = stringa & Left(depositi!merce & Space(16), 16)
                          stringa = stringa & Left(depositi!giacenza & Space(16), 16)
                          Print #1, stringa
                          depositi.MoveNext
                       Loop
                    Close #1
                    depositi.Close
                    Set depositi = Nothing
                    MsgBox "L'elenco dei depositi è disponibile nel file '" & App.Path & "\depositi.dat'", vbInformation, "Stampa depositi"
Exit Sub
errore:
    MsgBox Err.Description, vbExclamation
    
                    
End Sub

Public Sub stampa_fornitori()
On Error GoTo errore
                      Dim fornitori As New ADODB.Recordset
                   ' ragione sociale, indirizzo, città, telefono, e-mail
                   Open App.Path & "\fornitori.dat" For Output Access Write As #1
                   Print #1, "Stampa Elenco Fornitori ", Now
                   Print #1,
                   testata = Left("Ragione Sociale  " & Space(16), 16) & Left("Indirizzo " & Space(22), 22) & Left("Citta " & Space(16), 16) & Left("Telefono " & Space(16), 16) & Left("E-Mail " & Space(16), 16)
                   Print #1, testata
                   
                   fornitori.Open "Select * from fornitori ", deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
                   fornitori.MoveFirst
                     Do While fornitori.EOF = False
                        stringa = Left(fornitori!ragSocFornitore & Space(16), 16)
                        stringa = stringa & Left(fornitori!indFornitore & Space(22), 22)
                        stringa = stringa & Left(fornitori!cittaFornitore & Space(16), 16)
                        stringa = stringa & Left(fornitori!telefonoFornitore & Space(16), 16)
                        stringa = stringa & Left(fornitori!e_mailFornitore & Space(16), 16)
                        Print #1, stringa
                        fornitori.MoveNext
                     Loop
                     Close #1
                     fornitori.Close
                     Set fornitori = Nothing
                     MsgBox "L'elenco dei fornitori è disponibile nel file '" & App.Path & "\Fornitori.dat'", vbInformation, "Stampa fornitori"
Exit Sub
errore:
  MsgBox Err.Description, vbExclamation
       
End Sub

Public Sub stampa_giacenze()
On Error GoTo errore
Dim giac As New ADODB.Recordset
                     Set giac = New ADODB.Recordset
                     
                     
                     Open App.Path & "\giacenze.dat" For Output Access Write As #1
                     Print #1, "Stampa Elenco Giacenze ", Now
                     Print #1,
                     testata = Left("Id. Deposito " & Space(10), 10) & Left("Id. Movimento " & Space(15), 15) & Left("Giorno " & Space(10), 10) & Left("Ora  " & Space(10), 10) & Left("Quantità carico " & Space(18), 18) & Left("Quantità scarico " & Space(18), 18) & Left("Des. Merce " & Space(15), 15)
                     Print #1, testata
                        giac.Open "Select * from giacenze ", deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
                        giac.MoveFirst
                        Do While giac.EOF = False
                           stringa = Left(giac!idDeposito & Space(10), 10)
                           stringa = stringa & Left(giac!idMovimento & Space(10), 10)
                           stringa = stringa & Left(giac!giorno & Space(10), 10)
                           stringa = stringa & Left(giac!ora & Space(10), 10)
                           stringa = stringa & Left(giac!quant_carico & Space(15), 15)
                           stringa = stringa & Left(giac!quant_scarico & Space(15), 15)
                           stringa = stringa & Left(giac!desMerce & Space(15), 15)
                           Print #1, stringa
                           giac.MoveNext
                        Loop
                        Close #1
                        giac.Close
                        Set giac = Nothing
                        MsgBox "L'elenco delle giacenze è disponibile nel file '" & App.Path & "\giacenze.dat'", vbInformation, "Stampa giacenze"
Exit Sub
errore:
   MsgBox Err.Description, vbExclamation
End Sub

Public Sub stampa_merci()
On Error GoTo errore
 Dim merci As New ADODB.Recordset
                     Open App.Path & "\merci.dat" For Output Access Write As #1
                     Print #1, "Stampa Elenco Merci ", Now
                     Print #1,
                     testata = Left("Nome merce " & Space(16), 16)
                     Print #1, testata
                      merci.Open "Select * from merci ", deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
                      merci.MoveFirst
                         Do While Not merci.EOF = True
                            stringa = Left(merci!desMerce & Space(16), 16)
                            Print #1, stringa
                            merci.MoveNext
                         Loop
                         Close #1
                         merci.Close
                         Set merci = Nothing
                         MsgBox "L'elenco delle merci è disponibile nel file '" & App.Path & "\Merci.dat'", vbInformation, "Stampa merci"
Exit Sub
errore:
  MsgBox Err.Description, vbExclamation
End Sub

Public Sub stampa_movimenti_carico()
On Error GoTo errore
 Dim movCarico As New ADODB.Recordset
 Dim stringa As String
 
 Set movCarico = New ADODB.Recordset
 
                     Open App.Path & "\movimenti.dat" For Output Access Write As #1
                     Print #1, "Stampa Elenco Movimenti  ", Now
                     Print #1,
                     testata = Left("Data movimento  " & Space(16), 16) & Left("Ora   " & Space(16), 16) & Left("Quant. carico  " & Space(16), 16) & Left("Id. Merce " & Space(16), 16)
                     Print #1, testata
                     movCarico.Open "Select * from movCarico ", deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
                     movCarico.MoveFirst
                        Do While movCarico.EOF = False
                           stringa = Left(movCarico!dataMovimento & Space(16), 16) & Left(movCarico.Fields!ora & Space(16), 16)
                           stringa = stringa & Left(movCarico.Fields!quant_carico & Space(16), 16)
                           stringa = stringa & Left(movCarico!idMerce & Space(16), 16)
                           Print #1, stringa
                           movCarico.MoveNext
                        Loop
                        Close #1
                        movCarico.Close
                        Set movCarico = Nothing
                        MsgBox "L'elenco dei movimenti di carico è disponibile nel file " & App.Path & "\MovimentiCarico.dat'", vbInformation, "Stampa movimenti di carico"
          Exit Sub
errore:
  MsgBox Err.Description, vbExclamation
End Sub
Public Sub stampa_personale()
On Error GoTo errore
Dim personale As New ADODB.Recordset
                     Open App.Path & "\personale.dat" For Output Access Write As #1
                     Print #1, "Stampa  Elenco Personale  ", Now
                     Print #1,
                     testata = Left("Nome " & Space(16), 16) & Left("Cognome " & Space(16), 16) & Left("Città " & Space(16), 16) & Left("Telefono " & Space(16), 16) & Left("E - Mail " & Space(20), 20) & Left("Id. Deposito " & Space(16), 16)
                     Print #1, testata
                     personale.Open "Select * from personale ", deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
                     personale.MoveFirst
                        Do While personale.EOF = False
                           stringa = Left(personale.Fields!nome & Space(16), 16) & Left(personale.Fields!cognome & Space(16), 16)
                           stringa = stringa & Left(personale.Fields!citta & Space(16), 16) & Left(personale.Fields!telefono & Space(16), 16)
                           stringa = stringa & Left(personale.Fields!e_mail & Space(20), 20) & Left(personale.Fields!idDeposito & Space(16), 16)
                           Print #1, stringa
                           personale.MoveNext
                        Loop
                        Close #1
                        personale.Close
                        Set personale = Nothing
                        MsgBox "L'elenco del personale è disponibile nel file '" & App.Path & "\Personale.dat'", vbInformation, "Stampa personale"
Exit Sub
errore:
   MsgBox Err.Description, vbExclamation
End Sub
Public Sub stampa_trasporto()
On Error GoTo errore

Dim trasporto As New ADODB.Recordset
                      Open App.Path & "\trasportatori.dat" For Output Access Write As #1
                      Print #1, "Stampa elenco trasportatori  ", Now
                      Print #1,
                      testata = Left("Nome" & Space(16), 16) & Left("Cognome" & Space(16), 16) & Left("Indirizzo" & Space(16), 16) & Left("Città" & Space(16), 16) & Left("Telefono" & Space(16), 16) & Left("E - Mail" & Space(25), 25)
                      Print #1, testata
                      trasporto.Open "Select * from trasporto ", deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
                      trasporto.MoveFirst
                         Do While trasporto.EOF = False
                            stringa = Left(trasporto.Fields!nome & Space(16), 16)
                            stringa = stringa & Left(trasporto.Fields!cognome & Space(16), 16)
                            stringa = stringa & Left(trasporto.Fields!indirizzo & Space(16), 16)
                            stringa = stringa & Left(trasporto.Fields!citta & Space(16), 16)
                            stringa = stringa & Left(trasporto.Fields!telefono & Space(16), 16)
                            stringa = stringa & Left(trasporto.Fields!e_mail & Space(25), 25)
                        
                          
                            Print #1, stringa
                            trasporto.MoveNext
                         Loop
                         Close #1
                         trasporto.Close
                         Set trasporto = Nothing
                         MsgBox "L'elenco dei trasportatori è disponibile nel file '" & App.Path & "\Trasporto.dat'", vbInformation, "Stampa trasportatori"
                         
                         
Exit Sub
errore:
   MsgBox Err.Description, vbExclamation
   
   
       




End Sub
Public Sub stampa_movimenti_scarico()
On Error GoTo errore

 Dim movScarico As New ADODB.Recordset
 Dim stringa As String
 
 Set movScarico = New ADODB.Recordset
 
                     Open App.Path & "\movimentiScarico.dat" For Output Access Write As #1
                     Print #1, "Stampa Elenco Movimenti Scarico ", Now
                     Print #1,
                     testata = Left("Data movimento  " & Space(16), 16) & Left("Ora   " & Space(16), 16) & Left("Quant. scarico  " & Space(16), 16) & Left("Id. Merce " & Space(16), 16)
                     Print #1, testata
                     movScarico.Open "Select * from movSCarico ", deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
                     movScarico.MoveFirst
                        Do While movScarico.EOF = False
                           stringa = Left(movScarico!dataMovimento & Space(16), 16) & Left(movScarico.Fields!ora & Space(16), 16)
                           stringa = stringa & Left(movScarico.Fields!quant_scarico & Space(16), 16)
                           stringa = stringa & Left(movScarico!idMerce & Space(16), 16)
                           Print #1, stringa
                           movScarico.MoveNext
                        Loop
                        Close #1
                        movScarico.Close
                        Set movScarico = Nothing
                        MsgBox "L'elenco dei movimenti di scarico è disponibile nel file '" & App.Path & "\MovimentiScarico.dat'", vbInformation, "Stampa movimenti di scarico"
                        
Exit Sub
errore:
   MsgBox Err.Description
   
End Sub
Public Sub stampa_giacenze_sottoscorta()
On Error GoTo errore
Dim giac As New ADODB.Recordset
                     Set giac = New ADODB.Recordset
                     
                     
                     Open App.Path & "\giacenze.dat" For Output Access Write As #1
                     Print #1, "Stampa Elenco Giacenze ", Now
                     Print #1,
                     testata = Left("Id. Deposito " & Space(10), 10) & Left("Id. Movimento " & Space(15), 15) & Left("Giorno " & Space(10), 10) & Left("Ora  " & Space(10), 10) & Left("Quantità carico " & Space(18), 18) & Left("Quantità scarico " & Space(18), 18) & Left("Des. Merce " & Space(15), 15)
                     Print #1, testata
                        giac.Open "Select * from depositi where giacenza < giacMin", deDistribuzioni.cnDistribuzioni.ConnectionString, adOpenDynamic, adLockOptimistic
                        giac.MoveFirst
                        Do While giac.EOF = False
                           stringa = Left(giac!idDeposito & Space(10), 10)
                           stringa = stringa & Left(giac!idMovimento & Space(10), 10)
                           stringa = stringa & Left(giac!giorno & Space(10), 10)
                           stringa = stringa & Left(giac!ora & Space(10), 10)
                           stringa = stringa & Left(giac!quant_carico & Space(15), 15)
                           stringa = stringa & Left(giac!quant_scarico & Space(15), 15)
                           stringa = stringa & Left(giac!desMerce & Space(15), 15)
                           Print #1, stringa
                           giac.MoveNext
                        Loop
                        Close #1
                        giac.Close
                        Set giac = Nothing
                        MsgBox "L'elenco delle giacenze è disponibile nel file '" & App.Path & "\giacenze.dat'", vbInformation, "Stampa giacenze"
Exit Sub
errore:
   MsgBox Err.Description, vbExclamation
End Sub
