using s2industries.ZUGFeRD;
using s2industries.ZUGFeRD.PDF;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ERechnung.Models
{
    internal class XRechnung
    {
        private InvoiceDescriptor desc { get; set; }
        public InvoiceType Type { get; set; }
        public string InvoiceNumber { get; set; }
        public DateTime InvoiceDate { get; set; }
        public CurrencyCodes Currency { get; set; }
        public string BuyerReference { get; set; }
        public string OrderNo { get; set; }
        public DateTime OrderDate { get; set; }
        public string DeliveryNoteNo { get; set; }
        public DateTime DeliveryDate { get; set; }
        public string PaymentTerms { get; set; }
        public DateTime PaymentDueDate { get; set; }
        public Seller Seller { get; set; }
        public Buyer Buyer { get; set; }
        public Party DeliveryAddress { get; set; }
        public List<LineItem> LineItems { get; set; }
        public List<Bankkonto> BankAccounts { get; set; }
        public List<PaymentTerms> SkontoOptions { get; set; }
        public List<Note> Notes { get; set; }
        public List<InvoiceCharge> TradeCharges { get; set; }
        public List<TaxApplication> Taxes { get; set; }
        public decimal TotalNetAmount
        {
            get
            {
                return LineItems.Sum(x => x.LineTotal);
            }
        }
        public decimal TotalTaxAmount
        {
            get
            {
                return LineItems.Sum(x => x.TaxAmount) + TradeCharges.Sum(y => y.TaxAmount);
            }
        }
        public decimal TotalGrossAmount
        {
            get
            {
                return LineItems.Sum(x => x.Total) + TradeCharges.Sum(y => y.ActualAmount);
            }
        }
        public decimal TotalAllowanceChargeAmount { get; set; }
        public decimal TotalChargeAmount { get; set; }
        public decimal TotalPrepaidAmount { get; set; }
        public decimal TotalRoundingAmount { get; set; }
        public decimal TotalDueAmount
        {
            get
            {
                return TotalGrossAmount - TotalPrepaidAmount + TotalTaxAmount;
            }
        }

        // create XML from XRechnung object with s2industries.ZUGFeRD
        public bool CreateXML(string filePath)
        {
            bool success = true;
            FillInvoiceDescriptor();
            try
            {                
                FileStream stream = new FileStream(filePath, FileMode.Create, FileAccess.Write);
                desc.Save(stream: stream, version: ZUGFeRDVersion.Version23, profile: Profile.XRechnung, format: ZUGFeRDFormats.UBL);
                stream.Flush();
                stream.Close();
            }
            catch (Exception ex)
            {
                LogError(ex);                
                success = false;
            }
            return success;
        }

        public bool CreateZugferdXML(string filePath)
        {
            bool success = true;
            FillInvoiceDescriptor();
            try
            {
                FileStream stream = new FileStream(filePath, FileMode.Create, FileAccess.Write);
                desc.Save(stream: stream, version: ZUGFeRDVersion.Version23, profile: Profile.Extended, format: ZUGFeRDFormats.CII);
                stream.Flush();
                stream.Close();
            }
            catch (Exception ex)
            {
                LogError(ex);
                success = false;
            }
            return success;
        }

        public bool CreateCreditMemoXML(string filePath)
        {
            bool success = true;
            FillInvoiceDescriptor();
            try
            {
                FileStream stream = new FileStream(filePath, FileMode.Create, FileAccess.Write);
                desc.Save(stream: stream, version: ZUGFeRDVersion.Version23, profile: Profile.Comfort, format: ZUGFeRDFormats.CII);
                stream.Flush();
                stream.Close();
            }
            catch (Exception ex)
            {
                LogError(ex);
                success = false;
            }
            return success;
        }

        public bool CreatePDF(string inPDFPath, string outPDFPath)
        {
            bool success = true;
            FillInvoiceDescriptor();
            try
            {                
                InvoicePdfProcessor.SaveToPdf(outPDFPath, ZUGFeRDVersion.Version23, Profile.Extended, ZUGFeRDFormats.CII, inPDFPath, this.desc);
            }
            catch (Exception ex)
            {
                LogError(ex);
                success = false;
            }
            return success;
        }

        private void LogError(Exception ex)
        {
            try
            {
                string logPath = @"C:\Temp\ERechnung_Error.txt";

                if (!Directory.Exists(@"C:\Temp")) Directory.CreateDirectory(@"C:\Temp");

                using (StreamWriter sw = new StreamWriter(logPath, true))
                {
                    sw.WriteLine("--- " + DateTime.Now.ToString("g") + " ---");
                    sw.WriteLine("Message: " + ex.Message);
                    sw.WriteLine("StackTrace: " + ex.StackTrace);
                    if (ex.InnerException != null)
                    {
                        sw.WriteLine("Inner Exception: " + ex.InnerException.Message);
                        sw.WriteLine("Inner StackTrace: " + ex.InnerException.StackTrace);
                    }
                    sw.WriteLine("------------------------------------------");
                    sw.WriteLine();
                }
            }
            catch
            {                
            }
        }

        private void FillInvoiceDescriptor()
        {

            desc = InvoiceDescriptor.CreateInvoice(invoiceNo: this.InvoiceNumber, invoiceDate: this.InvoiceDate, currency: this.Currency);
            desc.Type = this.Type;                

            // Buyer Reference für gesamte Rechnung
            desc.ReferenceOrderNo = this.BuyerReference;

            // Order No für gesamte Rechnung            
            desc.SellerOrderReferencedDocument = new SellerOrderReferencedDocument()
            {
                ID = this.OrderNo,
                IssueDateTime = this.OrderDate
            };

            // Verwendungszweck für Zahlung:
            desc.PaymentReference = this.InvoiceNumber;

            // Daten Käufer
            desc.SetBuyer(name: this.Buyer.Name, postcode: this.Buyer.ZipCode, city: this.Buyer.City, street: this.Buyer.Street2, receiver: this.Buyer.Street, country: this.Buyer.Country, id: this.Buyer.ID);
            if(this.Buyer.VATID != "" && this.Buyer.VATID != null)
            {
                desc.AddBuyerTaxRegistration(no: this.Buyer.VATID, schemeID: TaxRegistrationSchemeID.VA);
            }
            if((this.Buyer.Contact != "" && this.Buyer.Contact != null) || (this.Buyer.Email != "" && this.Buyer.Email != null))
            {
                desc.SetBuyerContact(name: this.Buyer.Contact, emailAddress: this.Buyer.Email);
            }            
            desc.SetBuyerOrderReferenceDocument(orderNo: this.Buyer.OrderReferenceDocument, orderDate: this.OrderDate);
            desc.SetBuyerElectronicAddress(address: this.Buyer.Email, electronicAddressSchemeID: ElectronicAddressSchemeIdentifiers.ElectronicMailSmtp);

            string vendorNo;
            if(this.Seller.VendorNo != "" && this.Seller.VendorNo != null)
            {
                vendorNo = this.Seller.VendorNo;
            } else
            {
                vendorNo = this.Seller.ID;
            }

                // Daten Verkäufer
            desc.SetSeller(name: this.Seller.Name, postcode: this.Seller.ZipCode, city: this.Seller.City, street: this.Seller.Street, country: this.Seller.Country, id: vendorNo);
            desc.AddSellerTaxRegistration(no: this.Seller.VATID, schemeID: TaxRegistrationSchemeID.VA);
            desc.AddSellerTaxRegistration(no: this.Seller.TaxNumber, schemeID: TaxRegistrationSchemeID.FC);
            desc.SetSellerContact(name: this.Seller.Contact, orgunit: this.Seller.OrganizationUnit, emailAddress: this.Seller.Email, phoneno: this.Seller.Phone);
            desc.SetSellerElectronicAddress(address: this.Seller.Email, electronicAddressSchemeID: ElectronicAddressSchemeIdentifiers.ElectronicMailSmtp);
          
            // Lieferadresse
            desc.ShipTo = DeliveryAddress;

            // Lieferdatum
            if(this.Type == InvoiceType.CreditNote)
            {
                desc.ActualDeliveryDate = this.InvoiceDate;
            } else
            {
                desc.ActualDeliveryDate = this.DeliveryDate;
            }

            // Lieferscheinnummer
            if(this.DeliveryNoteNo != null && this.DeliveryNoteNo != "")
            {
                desc.SetDespatchAdviceReferencedDocument(this.DeliveryNoteNo, this.DeliveryDate);
            }            

            // Zahlungsbedingungen
            if(this.Type != InvoiceType.CreditNote)
            {
                desc.AddTradePaymentTerms(description: this.PaymentTerms, dueDate: this.PaymentDueDate);
            } else
            {
                desc.AddTradePaymentTerms("The credit will be applied.");
            }

            // Skonto Optionen
            foreach (PaymentTerms pt in this.SkontoOptions)
            {
                desc.AddTradePaymentTerms(pt.Description, pt.DueDate, pt.PaymentTermsType, pt.DueDays, pt.Percentage);
            }

            // Rechnungsnotizen
            foreach (Note curNote in this.Notes)
            {
                desc.AddNote(note: curNote.Content, subjectCode: curNote.SubjectCode);
            }

            // Rechnungspositionen
            foreach (LineItem lineItem in this.LineItems)
            {
                TradeLineItem curItem;
                try
                {
                    // Mit vorgegebener LineID
                    curItem = desc.AddTradeLineItem(lineID: lineItem.LineID, name: lineItem.Name, netUnitPrice: lineItem.UnitPrice, unitCode: lineItem.Unit, unitQuantity: lineItem.UnitQuantity, description: lineItem.Description, billedQuantity: lineItem.Quantity, grossUnitPrice: lineItem.UnitPrice, lineTotalAmount: lineItem.LineTotal, taxType: lineItem.TaxType, categoryCode: lineItem.TaxCategory, taxPercent: lineItem.TaxPercent, sellerAssignedID: lineItem.ID, buyerAssignedID: lineItem.CustomerID);
                }
                catch
                {
                    // Automatische Vergabe der Line ID
                    curItem = desc.AddTradeLineItem(name: lineItem.Name, netUnitPrice: lineItem.UnitPrice, unitCode: lineItem.Unit, unitQuantity: lineItem.UnitQuantity, description: lineItem.Description, billedQuantity: lineItem.Quantity, grossUnitPrice: lineItem.UnitPrice, lineTotalAmount: lineItem.LineTotal, taxType: lineItem.TaxType, categoryCode: lineItem.TaxCategory, taxPercent: lineItem.TaxPercent, sellerAssignedID: lineItem.ID, buyerAssignedID: lineItem.CustomerID);
                }

                switch (lineItem.TaxCategory)
                {
                    case TaxCategoryCodes.K:
                        curItem.TaxExemptionReason = "Kein Ausweis der Umsatzsteuer bei innergemeinschaftlichen Lieferungen";
                        curItem.TaxExemptionReasonCode = TaxExemptionReasonCodes.VATEX_EU_IC;
                        break;
                    case TaxCategoryCodes.G:
                        curItem.TaxExemptionReason = "Export outside the EU";
                        curItem.TaxExemptionReasonCode = TaxExemptionReasonCodes.VATEX_EU_G;
                        break;
                    case TaxCategoryCodes.AE:
                        curItem.TaxExemptionReason = "Steuerschuldnerschaft des Leistungsempfängers";
                        curItem.TaxExemptionReasonCode = TaxExemptionReasonCodes.VATEX_EU_AE;
                        break;
                }

                // Referenzen der Lieferposition
                curItem.SetOrderReferencedDocument(orderReferencedId: lineItem.OrderNo, orderReferencedDate: lineItem.OrderDate, orderReferencedLineId: lineItem.OrderLineID);
                curItem.SetDeliveryNoteReferencedDocument(deliveryNoteId: lineItem.DeliveryNo, deliveryNoteDate: lineItem.DeliveryDate, deliveryNoteReferencedLineId: lineItem.DeliveryLineID);
                
                // Ursprungsland
                curItem.OriginTradeCountry = lineItem.OriginCountry;

                // Discount / Rabatt
                if((lineItem.DiscountAmount > 0) || (lineItem.DiscountPercent > 0))
                {
                    curItem.AddSpecifiedTradeAllowance(currency:this.Currency,  basisAmount:lineItem.LineTotal+lineItem.DiscountAmount, actualAmount:lineItem.DiscountAmount,chargePercentage: lineItem.DiscountPercent, reason: "", reasonCode: AllowanceReasonCodes.Discount);
                }

                // Charge / Gebühr
                if ((lineItem.DiscountAmount < 0) || (lineItem.DiscountPercent < 0))
                {
                    // Kupferzuschlag
                    if(lineItem.CUPreisDel != 0)
                    {
                        curItem.AddSpecifiedTradeCharge(currency: this.Currency, basisAmount: null, actualAmount: lineItem.DiscountAmount * -1, reason: "Kupferzuschlag");
                    }                    
                }

                // Item Characteristics
                foreach(ItemCharacteristic ic in lineItem.ItemCharacteristics)
                {
                    curItem.AddApplicableProductCharacteristic(ic.Description, ic.Value);
                }

                // Item Notes
                foreach (Note curNote in lineItem.Notes)
                {
                    curItem.AssociatedDocument.Notes.Add(curNote);                    
                }

                if(this.Taxes.Count > 0)
                {
                    bool exists = false;
                    foreach(TaxApplication t in this.Taxes)
                    {
                        if (t.Percent == lineItem.TaxPercent && t.Category == lineItem.TaxCategory && !exists)
                        {
                            t.Amount += lineItem.LineTotal;
                            exists = true;
                        }
                    }
                    if (!exists)
                    {
                        this.Taxes.Add(new TaxApplication() { Category = lineItem.TaxCategory, Percent = lineItem.TaxPercent, Amount = lineItem.LineTotal });
                    }
                }
                else
                {
                    this.Taxes.Add(new TaxApplication() { Category = lineItem.TaxCategory, Percent = lineItem.TaxPercent, Amount = lineItem.LineTotal });
                }

            }

            // Invoice Level Charge
            foreach(InvoiceCharge ic in this.TradeCharges)
            {
                if (this.Taxes.Count > 0)
                {
                    bool exists = false;
                    foreach (TaxApplication t in this.Taxes)
                    {
                        if (t.Percent == ic.TaxPercent && t.Category == ic.TaxCategoryCode && !exists)
                        {
                            t.Amount += ic.ActualAmount;
                            exists = true;
                        }
                    }
                    if (!exists)
                    {
                        this.Taxes.Add(new TaxApplication() { Category = ic.TaxCategoryCode, Percent = ic.TaxPercent, Amount = ic.ActualAmount });
                    }
                }
                else
                {
                    this.Taxes.Add(new TaxApplication() { Category = ic.TaxCategoryCode, Percent = ic.TaxPercent, Amount = ic.ActualAmount });
                }
                desc.AddTradeCharge(basisAmount: null, currency: this.Currency, actualAmount: ic.ActualAmount, reason: ic.Reason, taxTypeCode: ic.TaxTypeCode, taxCategoryCode: ic.TaxCategoryCode, taxPercent: ic.TaxPercent, reasonCode: ic.ChargeReasonCode);
                this.TotalChargeAmount += ic.ActualAmount;
            }

            // Summen
                desc.SetTotals(
                    lineTotalAmount: this.TotalNetAmount,
                    chargeTotalAmount: this.TotalChargeAmount,
                    allowanceTotalAmount: this.TotalAllowanceChargeAmount,
                    taxBasisAmount: this.TotalGrossAmount,
                    taxTotalAmount: this.TotalTaxAmount,
                    grandTotalAmount: this.TotalGrossAmount + this.TotalTaxAmount,
                    totalPrepaidAmount: this.TotalPrepaidAmount,
                    duePayableAmount: this.TotalDueAmount);
                

            foreach(TaxApplication t in this.Taxes)
            {
                switch (t.Category)
                {
                    case TaxCategoryCodes.AE:
                        desc.AddApplicableTradeTax(basisAmount: t.Amount, percent: t.Percent, taxAmount: (t.Amount/100) * t.Percent, typeCode: TaxTypes.VAT, categoryCode: t.Category, exemptionReason: "Steuerschuldnerschaft des Leistungsempfängers", exemptionReasonCode: TaxExemptionReasonCodes.VATEX_EU_AE);
                        break;
                    case TaxCategoryCodes.G:
                        desc.AddApplicableTradeTax(basisAmount: t.Amount, percent: t.Percent, taxAmount: (t.Amount / 100) * t.Percent, typeCode: TaxTypes.VAT, categoryCode: t.Category, exemptionReason: "Export outside the EU", exemptionReasonCode: TaxExemptionReasonCodes.VATEX_EU_G);
                        break;
                    case TaxCategoryCodes.K:
                        desc.AddApplicableTradeTax(basisAmount: t.Amount, percent: t.Percent, taxAmount: (t.Amount / 100) * t.Percent, typeCode: TaxTypes.VAT, categoryCode: t.Category, exemptionReason: "Kein Ausweis der Umsatzsteuer bei innergemeinschaftlichen Lieferungen", exemptionReasonCode: TaxExemptionReasonCodes.VATEX_EU_IC);
                        break;
                    default:
                        desc.AddApplicableTradeTax(basisAmount: t.Amount, percent: t.Percent, taxAmount: (t.Amount / 100) * t.Percent, typeCode: TaxTypes.VAT, categoryCode: t.Category);
                        break;
                }                
            }
                
            // Zahlungsart
            desc.SetPaymentMeans(paymentCode: PaymentMeansTypeCodes.SEPACreditTransfer);

            // Bankkonten
            foreach (Bankkonto bankkonto in this.BankAccounts)
            {
                desc.AddCreditorFinancialAccount(iban: bankkonto.IBAN, bic: bankkonto.BIC, bankleitzahl: bankkonto.Bankleitzahl, bankName: bankkonto.Bankname, name: bankkonto.Kontoinhaber);
            }

            // X-Rechnung:
            //desc.BusinessProcess = "urn:fdc:peppol.eu:2017:poacc:billing:01:1.0";

        }
    }

    public class LineItem
    {
        public string ID { get; set; }
        public string Name { get; set; }
        public string LineID { get; set; }
        public string Description { get; set; }
        public string CustomerID { get; set; }
        public QuantityCodes Unit { get; set; }
        public decimal UnitQuantity { get; set; }
        public decimal Quantity { get; set; }
        public decimal UnitPrice { get; set; }
        public decimal LineTotal { get; set; }
        public decimal DiscountAmount { get; set; }
        public decimal DiscountPercent { get; set; }
        public decimal CUPreisDel {  get; set; }
        public string OrderNo { get; set; }
        public string OrderLineID { get; set; }
        public DateTime OrderDate { get; set; }
        public string DeliveryNo { get; set; }
        public string DeliveryLineID { get; set; }
        public DateTime DeliveryDate { get; set; }

        public decimal TaxAmount
        {
            get
            {
                return LineTotal * (TaxPercent / 100);
            }
        }
        public decimal Total
        {
            get
            {
                return LineTotal;
            }
        }
        public TaxTypes TaxType { get; set; }
        public TaxCategoryCodes TaxCategory { get; set; }
        public decimal TaxPercent { get; set; }
        public CountryCodes OriginCountry { get; set; }
        public List<ItemCharacteristic> ItemCharacteristics { get; set; }
        public List<Note> Notes { get; set; }

        public LineItem()
        {
            ItemCharacteristics = new List<ItemCharacteristic>();
            Notes = new List<Note>();
        }
    }

    public class Buyer
    {
        public string Name { get; set; }
        public string ZipCode { get; set; }
        public string City { get; set; }
        public string Street { get; set; }
        public string Street2 { get; set; }
        public CountryCodes Country { get; set; }
        public string VATID { get; set; }
        public TaxRegistrationSchemeID TaxRegistrationSchemeID { get; set; }
        public string Contact { get; set; }
        public string OrganizationUnit { get; set; }
        public string Email { get; set; }
        public string Phone { get; set; }
        public string ID { get; set; }
        public string OrderReferenceDocument { get; set; }
    }

    public class Seller : Buyer
    {
        public string TaxNumber { get; set; }
        public string TaxNumberType { get; set; }
        public string VendorNo { get; set; }
    }

    public class Bankkonto
    {
        public string IBAN { get; set; }
        public string BIC { get; set; }
        public string Bankleitzahl { get; set; }
        public string Bankname { get; set; }
        public string Kontoinhaber { get; set; }
    }

    public class InvoiceCharge
    {
        public decimal ActualAmount { get; set; }
        public string Reason { get; set; }
        public TaxTypes TaxTypeCode { get; set; }
        public TaxCategoryCodes TaxCategoryCode { get; set; }
        public decimal TaxPercent { get; set; }
        public ChargeReasonCodes ChargeReasonCode {  get; set; }
        public decimal TaxAmount
        {
            get
            {
                return (ActualAmount * TaxPercent)/ 100;
            }
        }
    }

    public class ItemCharacteristic
    {
        public string Description { get; set; }
        public string Value { get; set; }
    }

    public class TaxApplication
    {
        public decimal Percent { get; set; }
        public TaxCategoryCodes Category {  get; set; }
        public decimal Amount { get; set; }
    }
}
