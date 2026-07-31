Attribute VB_Name = "Modulo_File_Click"
Private Sub mnuFile_Click(Index As Integer)
            Select Case Index
                   Case Is = 1
                   Load frmClienti
                        frmClienti.Show
                   Case Is = 2
                   Load frmDepositi
                        frmDepositi.Show
                   Case Is = 3
                   Load frmFornitori
                        frmFornitori.Show
                   Case Is = 4
                   Load frmMerci
                        frmMerci.Show
                   Case Is = 5
                   Load frmMovimenti
                        frmMovimenti.Show
                   Case Is = 6
                   Load frmMovimentiScarico
                        frmMovimentiScarico.Show
                   Case Is = 7
                   Load frmPersonale
                        frmPersonale.Show
                   Case Is = 8
                   Load frmTrasporto
                        frmTrasporto.Show
                   Case Is = 9
                   Load frmPrincipale
                        frmPrincipale.Show
                        
                   Case Is = 10
                   Load frmControlloGiacenze
                        frmControlloGiacenze.Show
           End Select




End Sub

