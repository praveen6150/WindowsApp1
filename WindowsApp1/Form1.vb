Public Class Form1
    Private Sub CurrentStockToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles CurrentStockToolStripMenuItem.Click
        CurrentStock.MdiParent = Me
        CurrentStock.Show()
        CurrentStock.BringToFront()

    End Sub

    Private Sub DailyDispatchReportToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles DailyDispatchReportToolStripMenuItem.Click
        DailyDispatch.MdiParent = Me
        DailyDispatch.Show()
        DailyDispatch.BringToFront()

    End Sub

    Private Sub DailyDispatchCummulativeToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles DailyDispatchCummulativeToolStripMenuItem.Click
        DailyDispatchCum.MdiParent = Me
        DailyDispatchCum.Show()
        DailyDispatchCum.BringToFront()

    End Sub

    Private Sub LoadingBayReportToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles LoadingBayReportToolStripMenuItem.Click
        LoadingBay.MdiParent = Me
        LoadingBay.Show()
        LoadingBay.BringToFront()

    End Sub

    Private Sub SalesmanwiseIGCodeWiseToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SalesmanwiseIGCodeWiseToolStripMenuItem.Click
        SalesIGCode.MdiParent = Me
        SalesIGCode.Show()
        SalesIGCode.BringToFront()

    End Sub

    Private Sub PendingPurchaseOrderToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles PendingPurchaseOrderToolStripMenuItem.Click
        PendingPurchaseOrder.MdiParent = Me
        PendingPurchaseOrder.Show()
        PendingPurchaseOrder.BringToFront()

    End Sub

    Private Sub CallOfOrderToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles CallOfOrderToolStripMenuItem.Click
        CallOfOrder.MdiParent = Me
        CallOfOrder.Show()
        CallOfOrder.BringToFront()

    End Sub

    Private Sub ProductwiseCustomerSalesToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ProductwiseCustomerSalesToolStripMenuItem.Click
        SalesCustomerwise.MdiParent = Me
        SalesCustomerwise.Show()
        SalesCustomerwise.BringToFront()

    End Sub

    Private Sub DubaiPoliceReportToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles DubaiPoliceReportToolStripMenuItem.Click
        DubaiPoliceReport.MdiParent = Me
        DubaiPoliceReport.Show()
        DubaiPoliceReport.BringToFront()

    End Sub

    Private Sub SalesRegionwiseConsolidatedToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SalesRegionwiseConsolidatedToolStripMenuItem.Click
        SalesRegionWiseCon.MdiParent = Me
        SalesRegionWiseCon.Show()
        SalesRegionWiseCon.BringToFront()

    End Sub

    Private Sub RawMaterialConsumptionIGCodewiseToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles RawMaterialConsumptionIGCodewiseToolStripMenuItem.Click
        RawMaterialConsumptionIG.MdiParent = Me
        RawMaterialConsumptionIG.Show()
        RawMaterialConsumptionIG.BringToFront()

    End Sub

    Private Sub RawMaterialConsumptionDivisionwiseToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles RawMaterialConsumptionDivisionwiseToolStripMenuItem.Click
        RMConsmD.MdiParent = Me
        RMConsmD.Show()
        RMConsmD.BringToFront()

    End Sub

    Private Sub GRNGRIGRSReferencesToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles GRNGRIGRSReferencesToolStripMenuItem.Click
        GRIGRSGRN.MdiParent = Me
        GRIGRSGRN.Show()
        GRIGRSGRN.BringToFront()
    End Sub

    Private Sub HiredPickupIGCodeWeightwiseToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles HiredPickupIGCodeWeightwiseToolStripMenuItem.Click
        HiredIGWt.MdiParent = Me
        HiredIGWt.Show()
        HiredIGWt.BringToFront()

    End Sub

    Private Sub ProductwiseListingToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles ProductwiseListingToolStripMenuItem.Click
        PendingSOProd.MdiParent = Me
        PendingSOProd.Show()
        PendingSOProd.BringToFront()

    End Sub

    Private Sub DailyInvoiceReportToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles DailyInvoiceReportToolStripMenuItem.Click
        Daily_Invoice.MdiParent = Me
        Daily_Invoice.Show()
        Daily_Invoice.BringToFront()

    End Sub

    Private Sub SalesmanAgingToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles SalesmanAgingToolStripMenuItem.Click
        SalesmanAgingPDC.MdiParent = Me
        SalesmanAgingPDC.Show()
        SalesmanAgingPDC.BringToFront()

    End Sub

    Private Sub EcolabRMToolStripMenuItem_Click(sender As Object, e As EventArgs) Handles EcolabRMToolStripMenuItem.Click
        ELRM.MdiParent = Me
        ELRM.Show()
        ELRM.BringToFront()

    End Sub
End Class
