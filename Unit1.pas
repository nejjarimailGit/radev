unit Unit1;

interface

uses
  unit2,
  unit3,
  clipbrd,
  Data.Win.ADODB     ,
  System.Net.HttpClient,
  System.Net.URLClient,
  System.NetEncoding,
  System.Net.HttpClientComponent,
  System.StrUtils,
  Winapi.ShellAPI,

  Winapi.Windows, Winapi.Messages, System.SysUtils, System.Variants, System.Classes, Vcl.Graphics,
  Vcl.Controls, Vcl.Forms, Vcl.Dialogs, AdvOfficePager, Vcl.StdCtrls,
  AdvGroupBox, AdvOfficeButtons, cxGraphics, cxControls, cxLookAndFeels,
  cxLookAndFeelPainters, cxContainer, cxEdit, cxTextEdit, cxMaskEdit,
  cxDropDownEdit,
  DateUtils, AdvGlassButton, Vcl.ExtCtrls, AdvPanel, cxStyles, cxCustomData,
  cxFilter, cxData, cxDataStorage, cxNavigator, dxDateRanges,
  dxScrollbarAnnotations, Data.DB, cxDBData, cxGridLevel, cxClasses,
  cxGridCustomView, cxGridCustomTableView, cxGridTableView, cxGridDBTableView,
  cxGrid, Vcl.Menus, cxButtons, cxLabel, cxScrollBox, Vcl.ComCtrls, dxCore,
  cxDateUtils, Winapi.ShlObj, cxShellCommon, AdvUtil, AdvGlowButton, Vcl.Grids,
  AdvObj, BaseGrid, AdvGrid, cxImage, cxListView, cxShellListView,
  dxLayoutContainer, cxGridInplaceEditForm, cxSpinEdit, cxTimeEdit,
  cxCurrencyEdit, cxCalendar, AdvEdit, GradientLabel, AdvScrollBox, SMBox;

type
  TForm1 = class(TForm)
    cxScrollBox1: TcxScrollBox;
    AdvPanel6: TAdvPanel;
    AdvOfficePager1: TAdvOfficePager;
    AdvOfficePager11: TAdvOfficePage;
    AdvPanel1: TAdvPanel;
    AdvOfficeRadioGroup1: TAdvOfficeRadioGroup;
    cxComboBox_Expir1: TcxComboBox;
    cxComboBox_Effet1: TcxComboBox;
    cxComboBox_Le1: TcxComboBox;
    cxComboBox_LIbelle: TcxComboBox;
    cxComboBox_Expir2: TcxComboBox;
    cxComboBox_Effet2: TcxComboBox;
    cxComboBox_Le2: TcxComboBox;
    AdvGlass_Recherche: TAdvGlassButton;
    AdvPanel2: TAdvPanel;
    AdvPanel3: TAdvPanel;
    BtnExpiration: TcxButton;
    BtnEffet: TcxButton;
    BtnLe: TcxButton;
    BtnAjout: TcxButton;
    BtnOperation: TcxButton;
    UserCheckBox: TAdvOfficeCheckBox;
    RecSaisieDate: TcxComboBox;
    CxEgal: TcxButton;
    cxGrid1: TcxGrid;
    cxGrid1DBTableView1: TcxGridDBTableView;
    cxGrid1DBTableView1Attest: TcxGridDBColumn;
    cxGrid1DBTableView1Police: TcxGridDBColumn;
    cxGrid1DBTableView1Cie: TcxGridDBColumn;
    cxGrid1DBTableView1Assure: TcxGridDBColumn;
    cxGrid1DBTableView1Nature: TcxGridDBColumn;
    cxGrid1DBTableView1Etat: TcxGridDBColumn;
    cxGrid1DBTableView1Le: TcxGridDBColumn;
    cxGrid1DBTableView1Date_Effet: TcxGridDBColumn;
    cxGrid1DBTableView1Date_Expir: TcxGridDBColumn;
    cxGrid1DBTableView1Famille: TcxGridDBColumn;
    cxGrid1DBTableView1Famille_Ref: TcxGridDBColumn;
    cxGrid1DBTableView1Attest_Def: TcxGridDBColumn;
    cxGrid1DBTableView1TelSsc: TcxGridDBColumn;
    cxGrid1DBTableView1Matricule: TcxGridDBColumn;
    cxGrid1DBTableView1CinSsc: TcxGridDBColumn;
    cxGrid1DBTableView1Mt_Attest: TcxGridDBColumn;
    cxGrid1DBTableView1Reglement: TcxGridDBColumn;
    cxGrid1DBTableView1Rabais: TcxGridDBColumn;
    cxGrid1DBTableView1Solde: TcxGridDBColumn;
    cxGrid1DBTableView1CHQ_AG: TcxGridDBColumn;
    cxGrid1DBTableView1CHQ_IM: TcxGridDBColumn;
    cxGrid1DBTableView1CHQ_RM: TcxGridDBColumn;
    cxGrid1DBTableView1CHQ_NS: TcxGridDBColumn;
    cxGrid1DBTableView1ESP: TcxGridDBColumn;
    cxGrid1DBTableView1Nap_Paye: TcxGridDBColumn;
    cxGrid1DBTableView1Nap_Nb: TcxGridDBColumn;
    cxGrid1DBTableView1Garantie: TcxGridDBColumn;
    cxGrid1DBTableView1Observation: TcxGridDBColumn;
    cxGrid1DBTableView1AGR_NUM: TcxGridDBColumn;
    cxGrid1DBTableView1AGR_TYPE: TcxGridDBColumn;
    cxGrid1DBTableView1AGR_VILLE: TcxGridDBColumn;
    cxGrid1DBTableView1CRM: TcxGridDBColumn;
    cxGrid1DBTableView1Conducteur: TcxGridDBColumn;
    cxGrid1DBTableView1Remis_Clt: TcxGridDBColumn;
    cxGrid1DBTableView1Prelev_Cie: TcxGridDBColumn;
    cxGrid1DBTableView1Clos: TcxGridDBColumn;
    cxGrid1DBTableView1Valider: TcxGridDBColumn;
    cxGrid1DBTableView1Envoi_Cie: TcxGridDBColumn;
    cxGrid1DBTableView1Accuse_Cie: TcxGridDBColumn;
    cxGrid1DBTableView1Date_Envoi_Cie: TcxGridDBColumn;
    cxGrid1DBTableView1Date_Accuse_Cie: TcxGridDBColumn;
    cxGrid1DBTableView1Operateur: TcxGridDBColumn;
    cxGrid1DBTableView1Date_Ajout: TcxGridDBColumn;
    cxGrid1DBTableView1Login: TcxGridDBColumn;
    cxGrid1DBTableView1Date_Operation: TcxGridDBColumn;
    cxGrid1DBTableView1Nom_PC: TcxGridDBColumn;
    cxGrid1DBTableView1Date_Remise: TcxGridDBColumn;
    cxGrid1DBTableView1Id_Attest: TcxGridDBColumn;
    cxGrid1DBTableView1Agrement: TcxGridDBColumn;
    cxGrid1DBTableView1Date_Attest: TcxGridDBColumn;
    cxGrid1DBTableView1Mt_Fract: TcxGridDBColumn;
    cxGrid1DBTableView1Solde_Fract: TcxGridDBColumn;
    cxGrid1DBTableView1PNAUTO: TcxGridDBColumn;
    cxGrid1DBTableView1TXAUTO: TcxGridDBColumn;
    cxGrid1DBTableView1CNPACAUTO: TcxGridDBColumn;
    cxGrid1DBTableView1ACCAUTO: TcxGridDBColumn;
    cxGrid1DBTableView1PNPC_PTA: TcxGridDBColumn;
    cxGrid1DBTableView1TXPC_PTA: TcxGridDBColumn;
    cxGrid1DBTableView1CNPACPC_PTA: TcxGridDBColumn;
    cxGrid1DBTableView1ACCPC_PTA: TcxGridDBColumn;
    cxGrid1DBTableView1Profession: TcxGridDBColumn;
    cxGrid1DBTableView1Adresse: TcxGridDBColumn;
    cxGrid1DBTableView1Usage: TcxGridDBColumn;
    cxGrid1DBTableView1Ancien_Attest: TcxGridDBColumn;
    cxGrid1DBTableView1Marque: TcxGridDBColumn;
    cxGrid1DBTableView1Ville: TcxGridDBColumn;
    cxGrid1DBTableView1Dure: TcxGridDBColumn;
    cxGrid1DBTableView1Mois: TcxGridDBColumn;
    cxGrid1DBTableView1Jours: TcxGridDBColumn;
    cxGrid1DBTableView1Heure_Effet: TcxGridDBColumn;
    cxGrid1DBTableView1Heure_Expir: TcxGridDBColumn;
    cxGrid1DBTableView1Convention: TcxGridDBColumn;
    cxGrid1DBTableView1Obs_Recu: TcxGridDBColumn;
    cxGrid1DBTableView1SMS: TcxGridDBColumn;
    cxGrid1DBTableView1Obs1: TcxGridDBColumn;
    cxGrid1DBTableView1Obs2: TcxGridDBColumn;
    cxGrid1Level1: TcxGridLevel;
    AdvOfficePager12: TAdvOfficePage;
    AdvOfficePager13: TAdvOfficePage;
    Xlsx: TcxButton;
    Xls: TcxButton;
    NbreL: TcxButton;
    BtnWhatsApp: TcxButton;
    BtnSMS: TcxButton;
    NetHTTPClient1: TNetHTTPClient;
    CSV: TcxButton;
    AdvOfficePager3: TAdvOfficePager;
    Saisie: TAdvOfficePage;
    SMBox1: TSMBox;
    XLabAssuré: TGradientLabel;
    GradientLabel9: TGradientLabel;
    GradientLabel10: TGradientLabel;
    GradientLabel11: TGradientLabel;
    XLabMatricule: TGradientLabel;
    GradientLabel13: TGradientLabel;
    GradientLabel14: TGradientLabel;
    GradientLabel15: TGradientLabel;
    GradientLabel18: TGradientLabel;
    GradientLabel19: TGradientLabel;
    GradientLabel20: TGradientLabel;
    GradientLabel21: TGradientLabel;
    GradientLabel22: TGradientLabel;
    GradientLabel23: TGradientLabel;
    GradientLabel27: TGradientLabel;
    GradientLabel28: TGradientLabel;
    GradientLabel29: TGradientLabel;
    GradientLabel36: TGradientLabel;
    XAssure: TAdvEdit;
    XCINSsc: TAdvEdit;
    XAdresse: TAdvEdit;
    XTelSsc: TAdvEdit;
    XMatricule: TAdvEdit;
    XMarque: TAdvEdit;
    XFamille: TAdvEdit;
    XFamille_Ref: TAdvEdit;
    XGarantie: TAdvEdit;
    XObservation: TAdvEdit;
    XAgr_Num: TAdvEdit;
    XAgr_Type: TAdvEdit;
    XAgr_Ville: TAdvEdit;
    XConducteur: TAdvEdit;
    XAgrement: TAdvEdit;
    XProfession: TAdvEdit;
    XVille: TAdvEdit;
    XObs_Recu: TAdvEdit;
    XObs1: TAdvEdit;
    XObs2: TAdvEdit;
    XConvention: TAdvEdit;
    XSMS: TAdvOfficeCheckBox;
    SMBox3: TSMBox;
    GradientLabel5: TGradientLabel;
    GradientLabel6: TGradientLabel;
    GradientLabel7: TGradientLabel;
    GradientLabel31: TGradientLabel;
    GradientLabel32: TGradientLabel;
    GradientLabel25: TGradientLabel;
    GradientLabel33: TGradientLabel;
    GradientLabel34: TGradientLabel;
    GradientLabel4: TGradientLabel;
    GradientLabel16: TGradientLabel;
    GradientLabel17: TGradientLabel;
    GradientLabel26: TGradientLabel;
    GradientLabel30: TGradientLabel;
    GradientLabel3: TGradientLabel;
    GradientLabel2: TGradientLabel;
    XDurée: TAdvEdit;
    XCie: TAdvEdit;
    XCRM: TAdvEdit;
    XLibCie: TAdvEdit;
    XAttest: TAdvEdit;
    XPolice: TAdvEdit;
    XAttest_Def: TAdvEdit;
    XAncien_Attest: TAdvEdit;
    XLe: TcxDateEdit;
    XDate_Effet: TcxDateEdit;
    XDate_Expir: TcxDateEdit;
    XMt_Attest: TcxCurrencyEdit;
    XMt_Fract: TcxCurrencyEdit;
    XHeure_Effet: TcxTimeEdit;
    XHeure_Expir: TcxTimeEdit;
    XPeriode: TAdvEdit;
    XNbreJrs: TAdvEdit;
    AdvOfficeRadioGroup2: TAdvOfficeRadioGroup;
    BtnEnregistrer: TcxButton;
    BtnNePasEnregistrer: TcxButton;
    BtnVider: TcxButton;
    cxButton1: TcxButton;
    AdvOfficePager31: TAdvOfficePage;
    cxGrid2: TcxGrid;
    cxGrid2DBTableView1: TcxGridDBTableView;
    cxGrid2DBTableView1AGP: TcxGridDBColumn;
    cxGrid2DBTableView1Attestation: TcxGridDBColumn;
    cxGrid2DBTableView1Police: TcxGridDBColumn;
    cxGrid2DBTableView1Effet: TcxGridDBColumn;
    cxGrid2DBTableView1Expiration: TcxGridDBColumn;
    cxGrid2DBTableView1Assure: TcxGridDBColumn;
    cxGrid2DBTableView1PrimeTTC: TcxGridDBColumn;
    cxGrid2DBTableView1Reglement: TcxGridDBColumn;
    cxGrid2DBTableView1Debit: TcxGridDBColumn;
    cxGrid2DBTableView1Credit: TcxGridDBColumn;
    cxGrid2DBTableView1MP: TcxGridDBColumn;
    cxGrid2DBTableView1Etat: TcxGridDBColumn;
    cxGrid2DBTableView1SinAttest: TcxGridDBColumn;
    cxGrid2DBTableView1LibSin: TcxGridDBColumn;
    cxGrid2DBTableView1DateSin: TcxGridDBColumn;
    cxGrid2DBTableView1Cle: TcxGridDBColumn;
    cxGrid2DBTableView1RootGroup: TcxGridInplaceEditFormGroup;
    cxGrid2Level1: TcxGridLevel;
    AdvOfficePager32: TAdvOfficePage;
    cxGrid3: TcxGrid;
    cxGrid3DBTableView1: TcxGridDBTableView;
    cxGrid3DBTableView1IdMvt: TcxGridDBColumn;
    cxGrid3DBTableView1MP: TcxGridDBColumn;
    cxGrid3DBTableView1Debit: TcxGridDBColumn;
    cxGrid3DBTableView1Credit: TcxGridDBColumn;
    cxGrid3DBTableView1Etat: TcxGridDBColumn;
    cxGrid3DBTableView1Date_Etat: TcxGridDBColumn;
    cxGrid3DBTableView1BQ_T: TcxGridDBColumn;
    cxGrid3DBTableView1Date_Chq_T: TcxGridDBColumn;
    cxGrid3DBTableView1Num_Chq_T: TcxGridDBColumn;
    cxGrid3DBTableView1Proprietaire_Chq_T: TcxGridDBColumn;
    cxGrid3DBTableView1RefVB: TcxGridDBColumn;
    cxGrid3DBTableView1DateMaj: TcxGridDBColumn;
    cxGrid3DBTableView1DateAjout: TcxGridDBColumn;
    cxGrid3DBTableView1Date_MP: TcxGridDBColumn;
    cxGrid3DBTableView1Libelle: TcxGridDBColumn;
    cxGrid3DBTableView1Piece: TcxGridDBColumn;
    cxGrid3DBTableView1Avance_Chq: TcxGridDBColumn;
    cxGrid3DBTableView1Tel_T: TcxGridDBColumn;
    cxGrid3DBTableView1PourLeCompte: TcxGridDBColumn;
    cxGrid3DBTableView1BQ_C: TcxGridDBColumn;
    cxGrid3DBTableView1Date_BQ_C: TcxGridDBColumn;
    cxGrid3DBTableView1BQ_FOND: TcxGridDBColumn;
    cxGrid3DBTableView1Bordereau_versement: TcxGridDBColumn;
    cxGrid3DBTableView1Memo: TcxGridDBColumn;
    cxGrid3DBTableView1Nom_Fichier: TcxGridDBColumn;
    cxGrid3DBTableView1Dossier_Scan: TcxGridDBColumn;
    cxGrid3DBTableView1CIN_RC: TcxGridDBColumn;
    cxGrid3DBTableView1Entete: TcxGridDBColumn;
    cxGrid3DBTableView1L: TcxGridDBColumn;
    cxGrid3DBTableView1Id_Rap_Releve: TcxGridDBColumn;
    cxGrid3DBTableView1Ref_Ope_Bq: TcxGridDBColumn;
    cxGrid3DBTableView1Compte: TcxGridDBColumn;
    cxGrid3DBTableView1Journal: TcxGridDBColumn;
    cxGrid3DBTableView1Operateur: TcxGridDBColumn;
    cxGrid3DBTableView1Login: TcxGridDBColumn;
    cxGrid3DBTableView1Nom_PC: TcxGridDBColumn;
    cxGrid3DBTableView1Obs_Synch: TcxGridDBColumn;
    cxGrid3DBTableView1Num: TcxGridDBColumn;
    cxGrid3DBTableView1Clos: TcxGridDBColumn;
    cxGrid3DBTableView1Date_Clos: TcxGridDBColumn;
    cxGrid3DBTableView1Remboursement: TcxGridDBColumn;
    cxGrid3Level1: TcxGridLevel;
    cxGrid3Level2: TcxGridLevel;
    AdvGroupBoxButtonMvt: TAdvGroupBox;
    AdvGlassButton3: TAdvGlassButton;
    AdvGlassButton4: TAdvGlassButton;
    AdvGlassButton5: TAdvGlassButton;
    AdvGroupBoxEditMvt: TAdvGroupBox;
    cxLabel22: TcxLabel;
    cxLabel23: TcxLabel;
    AdvEditMvtDebit: TAdvEdit;
    cxLabel24: TcxLabel;
    AdvEditMvtCredit: TAdvEdit;
    cxLabel25: TcxLabel;
    AdvEditMvtNumChqT: TAdvEdit;
    cxLabel26: TcxLabel;
    cxLabel27: TcxLabel;
    cxLabel28: TcxLabel;
    AdvEditMvtProprietaireChqT: TAdvEdit;
    cxLabel29: TcxLabel;
    cxComboBoxMvtMP: TcxComboBox;
    cxComboBoxMvtEtatVers: TcxComboBox;
    cxComboBoxMvtEtatEncaiss: TcxComboBox;
    cxDateEditMvtDateChqT: TcxDateEdit;
    cxDateEditMvtDateEtatVers: TcxDateEdit;
    cxDateEditMvtDateEtatEncaiss: TcxDateEdit;
    cxComboBoxMvtBqT: TcxComboBox;
    AdvEditMvtId_Mvt: TAdvEdit;
    cxLabel30: TcxLabel;
    Button8: TButton;
    AdvOfficePage6: TAdvOfficePage;
    cxGrid7: TcxGrid;
    cxGrid7DBTableView1: TcxGridDBTableView;
    cxGrid7DBTableView1IDSinistre: TcxGridDBColumn;
    cxGrid7DBTableView1DateSinistre: TcxGridDBColumn;
    cxGrid7DBTableView1Lieu: TcxGridDBColumn;
    cxGrid7DBTableView1Nature: TcxGridDBColumn;
    cxGrid7DBTableView1Reference: TcxGridDBColumn;
    cxGrid7DBTableView1Attest: TcxGridDBColumn;
    cxGrid7DBTableView1Attest_T: TcxGridDBColumn;
    cxGrid7DBTableView1Police_T: TcxGridDBColumn;
    cxGrid7DBTableView1Matricule_T: TcxGridDBColumn;
    cxGrid7DBTableView1Cie_T: TcxGridDBColumn;
    cxGrid7DBTableView1Tel_T: TcxGridDBColumn;
    cxGrid7DBTableView1Assure_T: TcxGridDBColumn;
    cxGrid7DBTableView1Etat: TcxGridDBColumn;
    cxGrid7DBTableView1Date_Ope: TcxGridDBColumn;
    cxGrid7DBTableView1Date_Dec: TcxGridDBColumn;
    cxGrid7DBTableView1CategAssur: TcxGridDBColumn;
    cxGrid7DBTableView1Benef: TcxGridDBColumn;
    cxGrid7DBTableView1MtRec: TcxGridDBColumn;
    cxGrid7DBTableView1RefReg: TcxGridDBColumn;
    cxGrid7DBTableView1Obs: TcxGridDBColumn;
    cxGrid7DBTableView1Date_Indem: TcxGridDBColumn;
    cxGrid7DBTableView1Clos: TcxGridDBColumn;
    cxGrid7DBTableView1Date_Ajout: TcxGridDBColumn;
    cxGrid7DBTableView1Date_Maj: TcxGridDBColumn;
    cxGrid7DBTableView1Scan: TcxGridDBColumn;
    cxGrid7DBTableView1Operateur: TcxGridDBColumn;
    cxGrid7DBTableView1Login: TcxGridDBColumn;
    cxGrid7DBTableView1Indem_Cie_Cab: TcxGridDBColumn;
    cxGrid7DBTableView1Notification: TcxGridDBColumn;
    cxGrid7DBTableView1Quittance: TcxGridDBColumn;
    cxGrid7DBTableView1Date_Quittance: TcxGridDBColumn;
    cxGrid7DBTableView1Montant_Quittance: TcxGridDBColumn;
    cxGrid7DBTableView1RootGroup: TcxGridInplaceEditFormGroup;
    cxGrid7DBTableView1RootGroup1: TcxGridTableRowLayoutGroup;
    cxGrid7Level1: TcxGridLevel;
    AdvGroupBoxEditSin: TAdvGroupBox;
    cxLabel5: TcxLabel;
    cxLabel6: TcxLabel;
    cxLabel31: TcxLabel;
    cxLabel32: TcxLabel;
    cxLabel33: TcxLabel;
    cxLabel34: TcxLabel;
    cxLabel4: TcxLabel;
    cxLabel35: TcxLabel;
    AdvEditId_Sinistre: TAdvEdit;
    cxDateEditDateDec: TcxDateEdit;
    cxDateEditDateAcc: TcxDateEdit;
    AdvEditRefSin: TAdvEdit;
    cxComboBoxNatureSin: TcxComboBox;
    cxComboBoxEtatSin: TcxComboBox;
    AdvEditGarantieSin: TAdvEdit;
    AdvEditTauxRespSin: TAdvEdit;
    cxLabel36: TcxLabel;
    AdvEditMtExpert: TAdvEdit;
    cxLabel37: TcxLabel;
    cxLabel38: TcxLabel;
    cxLabel39: TcxLabel;
    cxLabel40: TcxLabel;
    AdvEditFranchise: TAdvEdit;
    AdvEditMtNet: TAdvEdit;
    AdvEditMtPaye: TAdvEdit;
    AdvEditRefPaye: TAdvEdit;
    AdvGroupBoxButtonSin: TAdvGroupBox;
    AdvGlassButton6: TAdvGlassButton;
    AdvGlassButton7: TAdvGlassButton;
    AdvGlassButton8: TAdvGlassButton;
    AdvOfficePage7: TAdvOfficePage;
    cxShellListView1: TcxShellListView;
    cxImage1: TcxImage;
    AdvGlassButton9: TAdvGlassButton;
    AdvOfficePage9: TAdvOfficePage;
    Button6: TButton;
    Button7: TButton;
    btnEditReport: TButton;
    ComboBox_Models: TComboBox;
    btnLoadModels: TButton;
    btnEditModel: TButton;
    btnSaveAsFR3: TButton;
    btnViewReport: TButton;
    AdvOfficePage5: TAdvOfficePage;
    AdvStringGrid1: TAdvStringGrid;
    AdvOfficePager33: TAdvOfficePage;
    AdvStringGrid2: TAdvStringGrid;
    AdvOfficePageFiltres: TAdvOfficePage;
    TAssure: TGradientLabel;
    TTelSsc: TGradientLabel;
    TFamille0: TGradientLabel;
    NbreCxGrid4: TGradientLabel;
    cxGrid4: TcxGrid;
    cxGrid4DBTableView1: TcxGridDBTableView;
    cxGrid4DBTableView1Attest: TcxGridDBColumn;
    cxGrid4DBTableView1Police: TcxGridDBColumn;
    cxGrid4DBTableView1Cie: TcxGridDBColumn;
    cxGrid4DBTableView1Assure: TcxGridDBColumn;
    cxGrid4DBTableView1Nature: TcxGridDBColumn;
    cxGrid4DBTableView1Etat: TcxGridDBColumn;
    cxGrid4DBTableView1Le: TcxGridDBColumn;
    cxGrid4DBTableView1Date_Effet: TcxGridDBColumn;
    cxGrid4DBTableView1Date_Expir: TcxGridDBColumn;
    cxGrid4DBTableView1Famille: TcxGridDBColumn;
    cxGrid4DBTableView1Famille_Ref: TcxGridDBColumn;
    cxGrid4DBTableView1Attest_Def: TcxGridDBColumn;
    cxGrid4DBTableView1TelSsc: TcxGridDBColumn;
    cxGrid4DBTableView1Matricule: TcxGridDBColumn;
    cxGrid4DBTableView1CinSsc: TcxGridDBColumn;
    cxGrid4DBTableView1Mt_Attest: TcxGridDBColumn;
    cxGrid4DBTableView1Reglement: TcxGridDBColumn;
    cxGrid4DBTableView1Rabais: TcxGridDBColumn;
    cxGrid4DBTableView1Solde: TcxGridDBColumn;
    cxGrid4DBTableView1CHQ_AG: TcxGridDBColumn;
    cxGrid4DBTableView1CHQ_IM: TcxGridDBColumn;
    cxGrid4DBTableView1CHQ_RM: TcxGridDBColumn;
    cxGrid4DBTableView1CHQ_NS: TcxGridDBColumn;
    cxGrid4DBTableView1ESP: TcxGridDBColumn;
    cxGrid4DBTableView1Nap_Paye: TcxGridDBColumn;
    cxGrid4DBTableView1Nap_Nb: TcxGridDBColumn;
    cxGrid4DBTableView1Garantie: TcxGridDBColumn;
    cxGrid4DBTableView1Observation: TcxGridDBColumn;
    cxGrid4DBTableView1AGR_NUM: TcxGridDBColumn;
    cxGrid4DBTableView1AGR_TYPE: TcxGridDBColumn;
    cxGrid4DBTableView1AGR_VILLE: TcxGridDBColumn;
    cxGrid4DBTableView1CRM: TcxGridDBColumn;
    cxGrid4DBTableView1Conducteur: TcxGridDBColumn;
    cxGrid4DBTableView1Remis_Clt: TcxGridDBColumn;
    cxGrid4DBTableView1Prelev_Cie: TcxGridDBColumn;
    cxGrid4DBTableView1Clos: TcxGridDBColumn;
    cxGrid4DBTableView1Valider: TcxGridDBColumn;
    cxGrid4DBTableView1Envoi_Cie: TcxGridDBColumn;
    cxGrid4DBTableView1Accuse_Cie: TcxGridDBColumn;
    cxGrid4DBTableView1Date_Envoi_Cie: TcxGridDBColumn;
    cxGrid4DBTableView1Date_Accuse_Cie: TcxGridDBColumn;
    cxGrid4DBTableView1Operateur: TcxGridDBColumn;
    cxGrid4DBTableView1Date_Ajout: TcxGridDBColumn;
    cxGrid4DBTableView1Login: TcxGridDBColumn;
    cxGrid4DBTableView1Date_Operation: TcxGridDBColumn;
    cxGrid4DBTableView1Nom_PC: TcxGridDBColumn;
    cxGrid4DBTableView1Date_Remise: TcxGridDBColumn;
    cxGrid4DBTableView1Id_Attest: TcxGridDBColumn;
    cxGrid4DBTableView1Agrement: TcxGridDBColumn;
    cxGrid4DBTableView1Date_Attest: TcxGridDBColumn;
    cxGrid4DBTableView1Mt_Fract: TcxGridDBColumn;
    cxGrid4DBTableView1Solde_Fract: TcxGridDBColumn;
    cxGrid4DBTableView1PNAUTO: TcxGridDBColumn;
    cxGrid4DBTableView1TXAUTO: TcxGridDBColumn;
    cxGrid4DBTableView1CNPACAUTO: TcxGridDBColumn;
    cxGrid4DBTableView1ACCAUTO: TcxGridDBColumn;
    cxGrid4DBTableView1PNPC_PTA: TcxGridDBColumn;
    cxGrid4DBTableView1TXPC_PTA: TcxGridDBColumn;
    cxGrid4DBTableView1CNPACPC_PTA: TcxGridDBColumn;
    cxGrid4DBTableView1ACCPC_PTA: TcxGridDBColumn;
    cxGrid4DBTableView1Profession: TcxGridDBColumn;
    cxGrid4DBTableView1Adresse: TcxGridDBColumn;
    cxGrid4DBTableView1Usage: TcxGridDBColumn;
    cxGrid4DBTableView1Ancien_Attest: TcxGridDBColumn;
    cxGrid4DBTableView1Marque: TcxGridDBColumn;
    cxGrid4DBTableView1Ville: TcxGridDBColumn;
    cxGrid4DBTableView1Dure: TcxGridDBColumn;
    cxGrid4DBTableView1Mois: TcxGridDBColumn;
    cxGrid4DBTableView1Jours: TcxGridDBColumn;
    cxGrid4DBTableView1Heure_Effet: TcxGridDBColumn;
    cxGrid4DBTableView1Heure_Expir: TcxGridDBColumn;
    cxGrid4DBTableView1Convention: TcxGridDBColumn;
    cxGrid4DBTableView1Obs_Recu: TcxGridDBColumn;
    cxGrid4DBTableView1SMS: TcxGridDBColumn;
    cxGrid4DBTableView1Obs1: TcxGridDBColumn;
    cxGrid4DBTableView1Obs2: TcxGridDBColumn;
    cxGrid4DBTableView1RootGroup: TcxGridInplaceEditFormGroup;
    cxGrid4Level1: TcxGridLevel;
    RGFiltres: TAdvOfficeRadioGroup;
    AdvOfficePageFamille: TAdvOfficePage;
    TFamille: TGradientLabel;
    NbreCxGrid5: TGradientLabel;
    TFamille_Ref: TcxComboBox;
    cxGrid5: TcxGrid;
    cxGrid5DBTableView1: TcxGridDBTableView;
    cxGrid5DBTableView1Attest: TcxGridDBColumn;
    cxGrid5DBTableView1Famille: TcxGridDBColumn;
    cxGrid5DBTableView1Famille_Ref: TcxGridDBColumn;
    cxGrid5DBTableView1Police: TcxGridDBColumn;
    cxGrid5DBTableView1Cie: TcxGridDBColumn;
    cxGrid5DBTableView1Assure: TcxGridDBColumn;
    cxGrid5DBTableView1Nature: TcxGridDBColumn;
    cxGrid5DBTableView1Etat: TcxGridDBColumn;
    cxGrid5DBTableView1Le: TcxGridDBColumn;
    cxGrid5DBTableView1Date_Effet: TcxGridDBColumn;
    cxGrid5DBTableView1Date_Expir: TcxGridDBColumn;
    cxGrid5DBTableView1Attest_Def: TcxGridDBColumn;
    cxGrid5DBTableView1TelSsc: TcxGridDBColumn;
    cxGrid5DBTableView1Matricule: TcxGridDBColumn;
    cxGrid5DBTableView1CinSsc: TcxGridDBColumn;
    cxGrid5DBTableView1Mt_Attest: TcxGridDBColumn;
    cxGrid5DBTableView1Reglement: TcxGridDBColumn;
    cxGrid5DBTableView1Rabais: TcxGridDBColumn;
    cxGrid5DBTableView1Solde: TcxGridDBColumn;
    cxGrid5DBTableView1CHQ_AG: TcxGridDBColumn;
    cxGrid5DBTableView1CHQ_IM: TcxGridDBColumn;
    cxGrid5DBTableView1CHQ_RM: TcxGridDBColumn;
    cxGrid5DBTableView1CHQ_NS: TcxGridDBColumn;
    cxGrid5DBTableView1ESP: TcxGridDBColumn;
    cxGrid5DBTableView1Nap_Paye: TcxGridDBColumn;
    cxGrid5DBTableView1Nap_Nb: TcxGridDBColumn;
    cxGrid5DBTableView1Garantie: TcxGridDBColumn;
    cxGrid5DBTableView1Observation: TcxGridDBColumn;
    cxGrid5DBTableView1AGR_NUM: TcxGridDBColumn;
    cxGrid5DBTableView1AGR_TYPE: TcxGridDBColumn;
    cxGrid5DBTableView1AGR_VILLE: TcxGridDBColumn;
    cxGrid5DBTableView1CRM: TcxGridDBColumn;
    cxGrid5DBTableView1Conducteur: TcxGridDBColumn;
    cxGrid5DBTableView1Remis_Clt: TcxGridDBColumn;
    cxGrid5DBTableView1Prelev_Cie: TcxGridDBColumn;
    cxGrid5DBTableView1Clos: TcxGridDBColumn;
    cxGrid5DBTableView1Valider: TcxGridDBColumn;
    cxGrid5DBTableView1Envoi_Cie: TcxGridDBColumn;
    cxGrid5DBTableView1Accuse_Cie: TcxGridDBColumn;
    cxGrid5DBTableView1Date_Envoi_Cie: TcxGridDBColumn;
    cxGrid5DBTableView1Date_Accuse_Cie: TcxGridDBColumn;
    cxGrid5DBTableView1Operateur: TcxGridDBColumn;
    cxGrid5DBTableView1Date_Ajout: TcxGridDBColumn;
    cxGrid5DBTableView1Login: TcxGridDBColumn;
    cxGrid5DBTableView1Date_Operation: TcxGridDBColumn;
    cxGrid5DBTableView1Nom_PC: TcxGridDBColumn;
    cxGrid5DBTableView1Date_Remise: TcxGridDBColumn;
    cxGrid5DBTableView1Id_Attest: TcxGridDBColumn;
    cxGrid5DBTableView1Agrement: TcxGridDBColumn;
    cxGrid5DBTableView1Date_Attest: TcxGridDBColumn;
    cxGrid5DBTableView1Mt_Fract: TcxGridDBColumn;
    cxGrid5DBTableView1Solde_Fract: TcxGridDBColumn;
    cxGrid5DBTableView1PNAUTO: TcxGridDBColumn;
    cxGrid5DBTableView1TXAUTO: TcxGridDBColumn;
    cxGrid5DBTableView1CNPACAUTO: TcxGridDBColumn;
    cxGrid5DBTableView1ACCAUTO: TcxGridDBColumn;
    cxGrid5DBTableView1PNPC_PTA: TcxGridDBColumn;
    cxGrid5DBTableView1TXPC_PTA: TcxGridDBColumn;
    cxGrid5DBTableView1CNPACPC_PTA: TcxGridDBColumn;
    cxGrid5DBTableView1ACCPC_PTA: TcxGridDBColumn;
    cxGrid5DBTableView1Profession: TcxGridDBColumn;
    cxGrid5DBTableView1Adresse: TcxGridDBColumn;
    cxGrid5DBTableView1Usage: TcxGridDBColumn;
    cxGrid5DBTableView1Ancien_Attest: TcxGridDBColumn;
    cxGrid5DBTableView1Marque: TcxGridDBColumn;
    cxGrid5DBTableView1Ville: TcxGridDBColumn;
    cxGrid5DBTableView1Dure: TcxGridDBColumn;
    cxGrid5DBTableView1Mois: TcxGridDBColumn;
    cxGrid5DBTableView1Jours: TcxGridDBColumn;
    cxGrid5DBTableView1Heure_Effet: TcxGridDBColumn;
    cxGrid5DBTableView1Heure_Expir: TcxGridDBColumn;
    cxGrid5DBTableView1Convention: TcxGridDBColumn;
    cxGrid5DBTableView1Obs_Recu: TcxGridDBColumn;
    cxGrid5DBTableView1SMS: TcxGridDBColumn;
    cxGrid5DBTableView1Obs1: TcxGridDBColumn;
    cxGrid5DBTableView1Obs2: TcxGridDBColumn;
    cxGrid5Level1: TcxGridLevel;
    Button10: TButton;
    AdvOfficePageImporter: TAdvOfficePage;
    cxGrid6: TcxGrid;
    cxGrid6DBTableView1: TcxGridDBTableView;
    cxGrid6DBTableView1Attest: TcxGridDBColumn;
    cxGrid6DBTableView1Police: TcxGridDBColumn;
    cxGrid6DBTableView1Cie: TcxGridDBColumn;
    cxGrid6DBTableView1Assure: TcxGridDBColumn;
    cxGrid6DBTableView1Nature: TcxGridDBColumn;
    cxGrid6DBTableView1Etat: TcxGridDBColumn;
    cxGrid6DBTableView1Le: TcxGridDBColumn;
    cxGrid6DBTableView1Date_Effet: TcxGridDBColumn;
    cxGrid6DBTableView1Date_Expir: TcxGridDBColumn;
    cxGrid6DBTableView1Famille: TcxGridDBColumn;
    cxGrid6DBTableView1Famille_Ref: TcxGridDBColumn;
    cxGrid6DBTableView1Attest_Def: TcxGridDBColumn;
    cxGrid6DBTableView1TelSsc: TcxGridDBColumn;
    cxGrid6DBTableView1Matricule: TcxGridDBColumn;
    cxGrid6DBTableView1CinSsc: TcxGridDBColumn;
    cxGrid6DBTableView1Mt_Attest: TcxGridDBColumn;
    cxGrid6DBTableView1Reglement: TcxGridDBColumn;
    cxGrid6DBTableView1Rabais: TcxGridDBColumn;
    cxGrid6DBTableView1Solde: TcxGridDBColumn;
    cxGrid6DBTableView1CHQ_AG: TcxGridDBColumn;
    cxGrid6DBTableView1CHQ_IM: TcxGridDBColumn;
    cxGrid6DBTableView1CHQ_RM: TcxGridDBColumn;
    cxGrid6DBTableView1CHQ_NS: TcxGridDBColumn;
    cxGrid6DBTableView1ESP: TcxGridDBColumn;
    cxGrid6DBTableView1Nap_Paye: TcxGridDBColumn;
    cxGrid6DBTableView1Nap_Nb: TcxGridDBColumn;
    cxGrid6DBTableView1Garantie: TcxGridDBColumn;
    cxGrid6DBTableView1Observation: TcxGridDBColumn;
    cxGrid6DBTableView1AGR_NUM: TcxGridDBColumn;
    cxGrid6DBTableView1AGR_TYPE: TcxGridDBColumn;
    cxGrid6DBTableView1AGR_VILLE: TcxGridDBColumn;
    cxGrid6DBTableView1CRM: TcxGridDBColumn;
    cxGrid6DBTableView1Conducteur: TcxGridDBColumn;
    cxGrid6DBTableView1Remis_Clt: TcxGridDBColumn;
    cxGrid6DBTableView1Prelev_Cie: TcxGridDBColumn;
    cxGrid6DBTableView1Clos: TcxGridDBColumn;
    cxGrid6DBTableView1Valider: TcxGridDBColumn;
    cxGrid6DBTableView1Envoi_Cie: TcxGridDBColumn;
    cxGrid6DBTableView1Accuse_Cie: TcxGridDBColumn;
    cxGrid6DBTableView1Date_Envoi_Cie: TcxGridDBColumn;
    cxGrid6DBTableView1Date_Accuse_Cie: TcxGridDBColumn;
    cxGrid6DBTableView1Operateur: TcxGridDBColumn;
    cxGrid6DBTableView1Date_Ajout: TcxGridDBColumn;
    cxGrid6DBTableView1Login: TcxGridDBColumn;
    cxGrid6DBTableView1Date_Operation: TcxGridDBColumn;
    cxGrid6DBTableView1Nom_PC: TcxGridDBColumn;
    cxGrid6DBTableView1Date_Remise: TcxGridDBColumn;
    cxGrid6DBTableView1Id_Attest: TcxGridDBColumn;
    cxGrid6DBTableView1Agrement: TcxGridDBColumn;
    cxGrid6DBTableView1Date_Attest: TcxGridDBColumn;
    cxGrid6DBTableView1Mt_Fract: TcxGridDBColumn;
    cxGrid6DBTableView1Solde_Fract: TcxGridDBColumn;
    cxGrid6DBTableView1PNAUTO: TcxGridDBColumn;
    cxGrid6DBTableView1TXAUTO: TcxGridDBColumn;
    cxGrid6DBTableView1CNPACAUTO: TcxGridDBColumn;
    cxGrid6DBTableView1ACCAUTO: TcxGridDBColumn;
    cxGrid6DBTableView1PNPC_PTA: TcxGridDBColumn;
    cxGrid6DBTableView1TXPC_PTA: TcxGridDBColumn;
    cxGrid6DBTableView1CNPACPC_PTA: TcxGridDBColumn;
    cxGrid6DBTableView1ACCPC_PTA: TcxGridDBColumn;
    cxGrid6DBTableView1Profession: TcxGridDBColumn;
    cxGrid6DBTableView1Adresse: TcxGridDBColumn;
    cxGrid6DBTableView1Usage: TcxGridDBColumn;
    cxGrid6DBTableView1Ancien_Attest: TcxGridDBColumn;
    cxGrid6DBTableView1Marque: TcxGridDBColumn;
    cxGrid6DBTableView1Ville: TcxGridDBColumn;
    cxGrid6DBTableView1Dure: TcxGridDBColumn;
    cxGrid6DBTableView1Mois: TcxGridDBColumn;
    cxGrid6DBTableView1Jours: TcxGridDBColumn;
    cxGrid6DBTableView1Heure_Effet: TcxGridDBColumn;
    cxGrid6DBTableView1Heure_Expir: TcxGridDBColumn;
    cxGrid6DBTableView1Convention: TcxGridDBColumn;
    cxGrid6DBTableView1Obs_Recu: TcxGridDBColumn;
    cxGrid6DBTableView1SMS: TcxGridDBColumn;
    cxGrid6DBTableView1Obs1: TcxGridDBColumn;
    cxGrid6DBTableView1Obs2: TcxGridDBColumn;
    cxGrid6Level1: TcxGridLevel;
    Button13: TButton;
    Button14: TButton;
    AdvGlowButton2: TAdvGlowButton;
    AdvOfficePage1: TAdvOfficePage;
    AdvOfficePage2: TAdvOfficePage;
    SMBox2: TSMBox;
    GradientLabel24: TGradientLabel;
    GradientLabel35: TGradientLabel;
    Connexion: TAdvGlassButton;
    XLogin: TcxMaskEdit;
    XMotDePasse: TcxMaskEdit;
    Deconnexion: TAdvGlassButton;
    procedure cxComboBox_Expir1Exit(Sender: TObject);
    procedure cxComboBox_Expir2Exit(Sender: TObject);
    procedure cxComboBox_Effet1Exit(Sender: TObject);
    procedure cxComboBox_Effet2Exit(Sender: TObject);
    procedure cxComboBox_Le1Exit(Sender: TObject);
    procedure cxComboBox_Le2Exit(Sender: TObject);
    procedure cxComboBox_LIbelleExit(Sender: TObject);
    procedure AdvGlass_RechercheClick(Sender: TObject);
    procedure BtnExpirationClick(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure BtnEffetClick(Sender: TObject);
    procedure BtnLeClick(Sender: TObject);
    procedure BtnAjoutClick(Sender: TObject);
    procedure BtnOperationClick(Sender: TObject);
    procedure AdvGlassButton1Click(Sender: TObject);
    procedure UserCheckBoxClick(Sender: TObject);
    procedure DeconnexionClick(Sender: TObject);
    procedure XlsxClick(Sender: TObject);
    procedure XlsClick(Sender: TObject);
    procedure MajNbreLignes;
    procedure OpenWhatsApp(const Tel, MessageText: string);
    procedure BtnWhatsAppClick(Sender: TObject);

    procedure ExportSelectionToCSV;
    procedure CSVClick(Sender: TObject);
    procedure BtnSMSClick(Sender: TObject);
    procedure cxButton1Click(Sender: TObject);
    procedure AdvOfficeRadioGroup2Click(Sender: TObject);
    procedure FormShow(Sender: TObject);
    procedure XEditKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure DefinirOrdreSaisie;
    procedure XAncien_AttestKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
    procedure RendreBoutonsNavigables;
    procedure cxGrid1DBTableView1FocusedRecordChanged(
  Sender: TcxCustomGridTableView;
  APrevFocusedRecord, AFocusedRecord: TcxCustomGridRecord;
  ANewItemRecordFocusingChanged: Boolean);
  procedure RecupererFamille(const Famille: string; const FamilleRef: string);
  procedure ConnexionClick(Sender: TObject);


  private
    { Déclarations privées }

 FLastDateField: string;
  FCurrentLogin: string;
  procedure ReappliquerDernierFiltre;

  public
    { Déclarations publiques }
  end;

var
  Form1: TForm1;
  ModeSaisie: string = '';
implementation
uses
  cxGridExportLink, System.IOUtils;
{$R *.dfm}


procedure XInit_Production;
begin
with Form1 do begin
  XAttest.Clear;
  XPolice.Clear;
  XCie.Clear;
  XAssure.Clear;
  XLe.Date := Now;
  XDate_Effet.Date := Now;
  XDate_Expir.Date := Now;
  XFamille.Clear;
  XFamille_Ref.Clear;
  XAttest_Def.Clear;
  XTelSsc.Clear;
  XMatricule.Clear;
  XCinSsc.Clear;
  XMt_Attest.Clear;
  XGarantie.Clear;
  XObservation.Clear;
  XAGR_NUM.Clear;
  XAGR_TYPE.Clear;
  XAGR_VILLE.Clear;
  XCRM.Clear;
  XConducteur.Clear;
end;
end;

procedure XInit_Complement;
begin
with Form1 do begin
  XAgrement.Clear;
  XProfession.Clear;
  XAdresse.Clear;
  XAncien_Attest.Clear;
  XMarque.Clear;
  XVille.Clear;
  XDurée.Clear;
  XHeure_Effet.Clear;
  XHeure_Expir.Clear;
  XConvention.Clear;
  XObs_Recu.Clear;
 // XSMS.Checked := False;
  XObs1.Clear;
  XObs2.Clear;
  XMt_Fract.Clear;
end;
end;


     procedure ActiverXAdvEdit(Actif: Boolean);
begin
  With Form1 do
  begin
    XAttest.Enabled        := Actif;
    XPolice.Enabled        := Actif;
    XCie.Enabled           := Actif;
    XAssure.Enabled        := Actif;
    XLe.Enabled            := Actif;
    XDate_Effet.Enabled    := Actif;
    XDate_Expir.Enabled    := Actif;
    XFamille.Enabled       := Actif;
    XFamille_Ref.Enabled   := Actif;
    XAttest_Def.Enabled    := Actif;
    XTelSsc.Enabled        := Actif;
    XMatricule.Enabled     := Actif;
    XCinSsc.Enabled        := Actif;
    XMt_Attest.Enabled     := Actif;
    XGarantie.Enabled      := Actif;
    XObservation.Enabled   := Actif;

    // ✅ Les 3 champs que tu avais oubliés :
    XAGR_NUM.Enabled       := Actif;
    XAGR_TYPE.Enabled      := Actif;
    XAGR_VILLE.Enabled     := Actif;

    XCRM.Enabled           := Actif;
    XConducteur.Enabled    := Actif;
    XAdresse.Enabled       := Actif;
    XHeure_Effet.Enabled   := Actif;
    XHeure_Expir.Enabled   := Actif;
    XMarque.Enabled        := Actif;
    XPeriode.Enabled       := Actif;
    XVille.Enabled         := Actif;
    XProfession.Enabled    := Actif;
    XAgrement.Enabled      := Actif;
    XConvention.Enabled    := Actif;
    XObs_Recu.Enabled      := Actif;
    XObs1.Enabled          := Actif;
    XObs2.Enabled          := Actif;
    XMt_Fract.Enabled      := Actif;

    // Et éventuellement ton bouton "Enregistrer"
    BtnEnregistrer.Enabled := Actif;
  end;
end;



procedure ActiverChampsSaisie(Actif: Boolean);
begin
with form1 do begin
  XAssure.ReadOnly := not Actif;
  XFamille.ReadOnly := not Actif;
  XFamille_Ref.ReadOnly := not Actif;
  XProfession.ReadOnly := not Actif;
  XConducteur.ReadOnly := not Actif;
  XMatricule.ReadOnly := not Actif;
  XAgrement.ReadOnly := not Actif;


  XAgr_Num.ReadOnly := not Actif;
  XAgr_Type.ReadOnly := not Actif;
  XAgr_Ville.ReadOnly := not Actif;

  XAdresse.ReadOnly := not Actif;
  XMarque.ReadOnly := not Actif;
  XVille.ReadOnly := not Actif;
  XGarantie.ReadOnly := not Actif;
  XObservation.ReadOnly := not Actif;
  XCRM.ReadOnly := not Actif;
  XCie.ReadOnly := not Actif;
  XTelSsc.ReadOnly := not Actif;
  XCinSsc.ReadOnly := not Actif;
  XAttest.ReadOnly := not Actif;
  XAttest_Def.ReadOnly := not Actif;
  XAncien_Attest.ReadOnly := not Actif;
  XPolice.ReadOnly := not Actif;
  XMt_Attest.Properties.ReadOnly:=not Actif;        // AssignedValues.ReadOnly:= True;
  XMt_Fract.Properties.ReadOnly:=not Actif;                 //AssignedValues.ReadOnly:= not Actif;
  XConvention.ReadOnly := not Actif;
  XObs_Recu.ReadOnly := not Actif;
  XObs1.ReadOnly := not Actif;
  XObs2.ReadOnly := not Actif;

  XLe.Enabled := Actif;
  XDate_Effet.Enabled := Actif;
  XDate_Expir.Enabled := Actif;
  XHeure_Effet.Enabled := Actif;
  XHeure_Expir.Enabled := Actif;
  XSMS.Enabled := Actif;

  AdvOfficeRadioGroup2.Enabled:=Actif;
  BtnEnregistrer.Enabled:=Actif;
end;
end;


function PhoneAsExcelText(const TelE164: string): string;
begin
  // Force Excel à garder le téléphone en TEXTE (pas de E+11)
  Result := '="' + TelE164 + '"';
end;

function CsvQuote(const S: string): string;
begin
  Result := '"' + StringReplace(S, '"', '""', [rfReplaceAll]) + '"';
end;

 function NormalizeMoroccoToE164(const Raw: string): string;
var
  S: string;
begin
  S := Trim(Raw);
  S := StringReplace(S, ' ', '', [rfReplaceAll]);
  S := StringReplace(S, '-', '', [rfReplaceAll]);
  S := StringReplace(S, '.', '', [rfReplaceAll]);

  if S = '' then Exit('');

  // Déjà +...
  if (S[1] = '+') then
    Exit(S);

  // 00...
  if (Length(S) > 2) and (Copy(S,1,2) = '00') then
    Exit('+' + Copy(S,3,MaxInt));

  // 212...
  if (Length(S) >= 12) and (Copy(S,1,3) = '212') then
    Exit('+' + S);

  // 0XXXXXXXXX
  if (Length(S) = 10) and (S[1] = '0') then
    Exit('+212' + Copy(S,2,9));

  Result := S; // fallback
end;

function xxCsvQuote(const S: string): string;
begin
  // CSV: double-quote + escape " -> ""
  Result := '"' + StringReplace(S, '"', '""', [rfReplaceAll]) + '"';
end;


function NormalizeTelToE164(const ATel: string): string;
var
  S: string;
begin
  S := Trim(ATel);
  S := StringReplace(S, ' ', '', [rfReplaceAll]);
  S := StringReplace(S, '-', '', [rfReplaceAll]);
  S := StringReplace(S, '.', '', [rfReplaceAll]);

  // Maroc: 06xxxxxxxx -> +2126xxxxxxx
  if (S <> '') and (S[1] = '0') then
    Result := '+212' + Copy(S, 2, MaxInt)
  else if (S <> '') and (S[1] <> '+') then
    Result := '+' + S
  else
    Result := S;
end;

function BuildMsgFromRow(AView: TcxGridDBTableView; ARow: TcxGridDataRow): string;
var
  R: Integer;
  Assure, Police, DateExpTxt: string;
  ColAssure, ColPolice, ColDateExp: TcxGridDBColumn;
  VDate: Variant;
begin
  ColAssure  := AView.GetColumnByFieldName('Assure') as TcxGridDBColumn;
  ColPolice  := AView.GetColumnByFieldName('Police') as TcxGridDBColumn;
  ColDateExp := AView.GetColumnByFieldName('Date_Expir') as TcxGridDBColumn;

  R := ARow.RecordIndex;

  Assure := VarToStr(AView.DataController.Values[R, ColAssure.Index]);
  Police := VarToStr(AView.DataController.Values[R, ColPolice.Index]);

  VDate := AView.DataController.Values[R, ColDateExp.Index];
  if VarIsNull(VDate) or VarIsEmpty(VDate) then
    DateExpTxt := ''
  else
    DateExpTxt := DateToStr(VarToDateTime(VDate));

  // Modèle personnalisable (vous pouvez modifier le texte ici)
  Result :=
    'Bonjour ' + Assure +
    ', votre contrat N° ' + Police +
    ' expire le ' + DateExpTxt +
    '. Rapide Assurance.';
end;

function RowHasValidDateExpir(AView: TcxGridDBTableView; ARow: TcxGridDataRow): Boolean;
var
  ColDateExp: TcxGridDBColumn;
  VDate: Variant;
begin
  ColDateExp := AView.GetColumnByFieldName('Date_Expir') as TcxGridDBColumn;
  VDate := AView.DataController.Values[ARow.RecordIndex, ColDateExp.Index];
  Result := not (VarIsNull(VDate) or VarIsEmpty(VDate));
end;


procedure xxExportSelectedRowsToSMSCSV(AView: TcxGridDBTableView; const FileName: string);
var
  SL: TStringList;
  I, R: Integer;
  BaseRow: TcxCustomGridRow;
  DataRow: TcxGridDataRow;
  TelRaw, TelE164, Msg: string;
  ColTel: TcxGridDBColumn;
begin
  if AView = nil then Exit;

  if AView.Controller.SelectedRowCount = 0 then
  begin
    ShowMessage('Aucune ligne sélectionnée (utilisez Ctrl+Clic).');
    Exit;
  end;

  ColTel := AView.GetColumnByFieldName('TelSsc') as TcxGridDBColumn;
  if ColTel = nil then
  begin
    ShowMessage('Colonne TelSsc introuvable.');
    Exit;
  end;

  SL := TStringList.Create;
  try
    SL.Add('Phone;Message');

    for I := 0 to AView.Controller.SelectedRowCount - 1 do
    begin
      BaseRow := AView.Controller.SelectedRows[I];

      // Ignorer les lignes non-data (groupes, en-têtes, etc.)
      if not (BaseRow is TcxGridDataRow) then
        Continue;

      DataRow := TcxGridDataRow(BaseRow);
      R := DataRow.RecordIndex;

      TelRaw := VarToStr(AView.DataController.Values[R, ColTel.Index]);
      TelE164 := NormalizeMoroccoToE164(TelRaw);
      if TelE164 = '' then
        Continue;

      Msg := BuildMsgFromRow(AView, DataRow);

      SL.Add(CsvQuote(TelE164) + ';' + CsvQuote(Msg));
    end;

    SL.SaveToFile(FileName, TEncoding.UTF8);
    ShowMessage('Export CSV terminé : ' + FileName);
  finally
    SL.Free;
  end;
end;
procedure ExportSelectedRowsToCSV(
  AView: TcxGridDBTableView;
  const FileName: string;
  const Canal: string  // 'SMS' ou 'WHATSAPP'
);
var
  SL, Preview: TStringList;
  I, R: Integer;
  BaseRow: TcxCustomGridRow;
  DataRow: TcxGridDataRow;
  TelRaw, TelE164, Msg: string;
  ColTel: TcxGridDBColumn;
begin
  if AView = nil then Exit;

  if AView.Controller.SelectedRowCount = 0 then
  begin
    ShowMessage('Aucune ligne sélectionnée (Ctrl+Clic).');
    Exit;
  end;

  ColTel := AView.GetColumnByFieldName('TelSsc') as TcxGridDBColumn;
  if ColTel = nil then
  begin
    ShowMessage('Colonne TelSsc introuvable.');
    Exit;
  end;

  // 1) Aperçu + validation
  Preview := TStringList.Create;
  try
    for I := 0 to AView.Controller.SelectedRowCount - 1 do
    begin
      BaseRow := AView.Controller.SelectedRows[I];
      if not (BaseRow is TcxGridDataRow) then
        Continue;

      DataRow := TcxGridDataRow(BaseRow);

      // Refus si Date_Expir vide
      if not RowHasValidDateExpir(AView, DataRow) then
      begin
        ShowMessage('Envoi refusé : Date_Expir vide sur au moins une ligne sélectionnée.');
        Exit;
      end;

      R := DataRow.RecordIndex;
      TelRaw  := VarToStr(AView.DataController.Values[R, ColTel.Index]);
      TelE164 := NormalizeMoroccoToE164(TelRaw);
      if TelE164 = '' then
        Continue;

      Msg := BuildMsgFromRow(AView, DataRow);
      Preview.Add(TelE164 + ' -> ' + Msg);
    end;

    if Preview.Count = 0 then
    begin
      ShowMessage('Aucune ligne exploitable (téléphone vide ou non valide).');
      Exit;
    end;

    // Limiter l’aperçu à 10 lignes
    while Preview.Count > 10 do
      Preview.Delete(Preview.Count - 1);

    if MessageDlg(
         'Aperçu (' + Canal + ') - premières lignes :' + sLineBreak + sLineBreak +
         Preview.Text + sLineBreak +
         'Confirmer la génération du CSV ?',
         mtConfirmation, [mbYes, mbNo], 0
       ) <> mrYes then
      Exit;

  finally
    Preview.Free;
  end;

  // 2) Export CSV
  SL := TStringList.Create;
  try
    SL.Add('Phone;Message');

    for I := 0 to AView.Controller.SelectedRowCount - 1 do
    begin
      BaseRow := AView.Controller.SelectedRows[I];
      if not (BaseRow is TcxGridDataRow) then
        Continue;

      DataRow := TcxGridDataRow(BaseRow);
      R := DataRow.RecordIndex;

      TelRaw  := VarToStr(AView.DataController.Values[R, ColTel.Index]);
      TelE164 := NormalizeMoroccoToE164(TelRaw);
      if TelE164 = '' then
        Continue;

      Msg := BuildMsgFromRow(AView, DataRow);

      // IMPORTANT: téléphone forcé en TEXTE pour Excel
      SL.Add(CsvQuote(PhoneAsExcelText(TelE164)) + ';' + CsvQuote(Msg));
    end;

    SL.SaveToFile(FileName, TEncoding.UTF8);
    ShowMessage('CSV ' + Canal + ' généré : ' + FileName);
  finally
    SL.Free;
  end;
end;


procedure xxExportCxGridToSMSCSV(AView: TcxGridDBTableView; const FileName: string);
var
  SL: TStringList;
  I: Integer;
  Row: TcxGridDataRow;
  R: Integer;
  ColTel, ColAssure, ColPolice, ColDateExp: TcxGridDBColumn;
  Tel, Assure, Police, DateExpTxt, Msg: string;
  VDate: Variant;
begin
  // Colonnes (par FieldName)
  ColTel     := AView.GetColumnByFieldName('TelSsc') as TcxGridDBColumn;
  ColAssure  := AView.GetColumnByFieldName('Assure') as TcxGridDBColumn;
  ColPolice  := AView.GetColumnByFieldName('Police') as TcxGridDBColumn;
  ColDateExp := AView.GetColumnByFieldName('Date_Expir') as TcxGridDBColumn;

  if AView.Controller.SelectedRowCount = 0 then
  begin
    ShowMessage('Aucune ligne sélectionnée.');
    Exit;
  end;

  SL := TStringList.Create;
  try
    SL.Add('Phone;Message'); // entête obligatoire

    for I := 0 to AView.Controller.SelectedRowCount - 1 do
    begin
      // ligne sélectionnée
      Row := AView.Controller.SelectedRows[I] as TcxGridDataRow;
      R := Row.RecordIndex; // index dans le DataController

      Tel    := VarToStr(AView.DataController.Values[R, ColTel.Index]);
      Assure := VarToStr(AView.DataController.Values[R, ColAssure.Index]);
      Police := VarToStr(AView.DataController.Values[R, ColPolice.Index]);

      VDate := AView.DataController.Values[R, ColDateExp.Index];
      if VarIsNull(VDate) or VarIsEmpty(VDate) then
        DateExpTxt := ''
      else
        DateExpTxt := DateToStr(VarToDateTime(VDate));

      // normalisation téléphone -> +212...
      Tel := StringReplace(Tel, ' ', '', [rfReplaceAll]);
      Tel := StringReplace(Tel, '-', '', [rfReplaceAll]);

      // si Tel commence par 0 -> +212...
      if (Tel <> '') and (Tel[1] = '0') then
        Tel := '+212' + Copy(Tel, 2, MaxInt)
      else if (Tel <> '') and (Tel[1] <> '+') then
        Tel := '+' + Tel;

      // message personnalisable
      Msg := 'Bonjour ' + Assure +
             ', votre contrat N° ' + Police +
             ' expire le ' + DateExpTxt +
             '. Rapide Assurance.';

      SL.Add(Tel + ';' + Msg);
    end;

    SL.SaveToFile(FileName, TEncoding.UTF8);
    ShowMessage('CSV généré : ' + FileName);
  finally
    SL.Free;
  end;
end;

 function NormalizePhoneToE164_MA(const TelRaw: string): string;
var
  S: string;
begin
  // Nettoyage : enlever espaces / tirets / points
  S := StringReplace(Trim(TelRaw), ' ', '', [rfReplaceAll]);
  S := StringReplace(S, '-', '', [rfReplaceAll]);
  S := StringReplace(S, '.', '', [rfReplaceAll]);

  // Cas déjà en +212...
  if (Length(S) >= 4) and (Copy(S, 1, 4) = '+212') then
    Exit(S);

  // Cas 00212...
  if (Length(S) >= 5) and (Copy(S, 1, 5) = '00212') then
    Exit('+' + Copy(S, 3, MaxInt));

  // Cas 06/07/05... (Maroc)
  if (Length(S) >= 2) and (S[1] = '0') and (S[2] in ['5','6','7']) then
    Exit('+212' + Copy(S, 2, MaxInt));

  // Sinon on renvoie tel quel (à vous de décider si vous bloquez)
  Result := S;
end;

function GetCellStrByField(const V: TcxGridDBTableView; const FieldName: string): string;
var
  Col: TcxGridDBColumn;
begin
  Result := '';
  Col := V.GetColumnByFieldName(FieldName);
  if Col <> nil then
    Result := Trim(VarToStr(V.Controller.FocusedRecord.Values[Col.Index]));
end;

function BuildMsgFromSelectedRow(const V: TcxGridDBTableView): string;
var
  Assure, Police, Attest, DateExp: string;
begin
  Assure  := GetCellStrByField(V, 'Assure');
  Police  := GetCellStrByField(V, 'Police');
  Attest  := GetCellStrByField(V, 'Attest');
  DateExp := GetCellStrByField(V, 'Date_Expir');

  // Modèle personnalisable (modifiez librement)
  Result :=
    'Bonjour ' + Assure + ',' + sLineBreak +
    'Rappel : votre contrat (Police ' + Police + ', Attest ' + Attest + ') ' +
    'expire le ' + DateExp + '.' + sLineBreak +
    'Merci de nous contacter pour le renouvellement.';
end;

procedure TForm1.MajNbreLignes;
var
  DS: TDataSet;
  N: Integer;
begin
  DS := nil;
  if (cxGrid1DBTableView1.DataController <> nil) and
     (cxGrid1DBTableView1.DataController.DataSource <> nil) then
    DS := cxGrid1DBTableView1.DataController.DataSource.DataSet;

  if (DS = nil) or (not DS.Active) then
  begin
    NbreL.Caption := 'Nbre : 0';
    Exit;
  end;

  DS.DisableControls;
  try
    DS.Last;
    N := DS.RecordCount;
  finally
    DS.EnableControls;
  end;

  NbreL.Caption := 'Nbre : ' + IntToStr(N);
end;

procedure TForm1.ExportSelectionToCSV;
var
  FN: string;
  SL: TStringList;
  I, RowIndex: Integer;
  V: TcxGridDBTableView;

  TelRaw, TelE164: string;
  Assure, Police, Attest, DateExp, Msg: string;

  function Csv(const S: string): string;
  begin
    // CSV standard : "..." et "" pour échapper les guillemets
    Result := '"' + StringReplace(S, '"', '""', [rfReplaceAll]) + '"';
  end;

begin
  V := cxGrid1DBTableView1;

  if V.Controller.SelectedRowCount = 0 then
  begin
    ShowMessage('Veuillez sélectionner au moins une ligne.');
    Exit;
  end;

  FN := TPath.Combine(
          TPath.GetDocumentsPath,
          'Export_SMS_' + FormatDateTime('yyyymmdd_hhnnss', Now) + '.csv'
        );

  SL := TStringList.Create;
  try
    // Entête ; (Excel FR)
    SL.Add('TelSsc;TelE164;Assure;Police;Attest;Date_Expir;Message');

    for I := 0 to V.Controller.SelectedRowCount - 1 do
    begin
      RowIndex := V.Controller.SelectedRows[I].RecordIndex;
      V.DataController.FocusedRecordIndex := RowIndex;

      TelRaw := GetCellStrByField(V, 'TelSsc');
      TelE164 := NormalizePhoneToE164_MA(TelRaw);

      Assure := GetCellStrByField(V, 'Assure');
      Police := GetCellStrByField(V, 'Police');
      Attest := GetCellStrByField(V, 'Attest');
      DateExp := GetCellStrByField(V, 'Date_Expir');

      // Protection : refuser si Tel vide
      if Trim(TelRaw) = '' then
        Continue;

      Msg := BuildMsgFromSelectedRow(V);

      SL.Add(
        Csv(TelRaw) + ';' +
        Csv(TelE164) + ';' +
        Csv(Assure) + ';' +
        Csv(Police) + ';' +
        Csv(Attest) + ';' +
        Csv(DateExp) + ';' +
        Csv(Msg)
      );
    end;

    SL.SaveToFile(FN, TEncoding.UTF8);
  finally
    SL.Free;
  end;

  ShowMessage('Export CSV terminé : ' + FN);
end;



function GetCellStr(V: TcxGridDBTableView; const FieldName: string): string;
begin
  Result := Trim(VarToStr(V.Controller.FocusedRecord.Values[
    V.GetColumnByFieldName(FieldName).Index
  ]));
end;

function BuildMsgFromFocusedRow(V: TcxGridDBTableView): string;
var
  Assure, Police, Attest, DateExp: string;
begin
  Assure := GetCellStr(V, 'Assure');
  Police := GetCellStr(V, 'Police');
  Attest := GetCellStr(V, 'Attest');
  DateExp :=GetCellStr(V, 'Date_Expir');

  // Modèle personnalisable (vous pourrez le modifier)
  Result :=
    'Bonjour ' + Assure + ',' + sLineBreak +
    'Rappel : votre contrat (Police ' + Police + ', Attest ' + Attest + ') ' +
    'expire le ' + DateExp + '.' + sLineBreak +
    'Merci de nous contacter pour le renouvellement.';
end;

 function NormalizeMarocTel(const ATel: string): string;
var
  T: string;
begin
  T := StringReplace(ATel, ' ', '', [rfReplaceAll]);
  T := StringReplace(T, '-', '', [rfReplaceAll]);
  T := StringReplace(T, '+', '', [rfReplaceAll]);

  // 06XXXXXXXX → 2126XXXXXXXX
  if T.StartsWith('06') then
    Result := '212' + Copy(T, 2, MaxInt)
  else
    Result := T;
end;

procedure TForm1.OpenWhatsApp(const Tel, MessageText: string);
var
  TelIntl, Url: string;
begin
  TelIntl := NormalizeMarocTel(Tel);

  Url :=
    'https://wa.me/' + TelIntl +
    '?text=' + TNetEncoding.URL.Encode(MessageText);

  ShellExecute(0, 'open', PChar(Url), nil, nil, SW_SHOWNORMAL);
end;


function GetSelectedDateFromUI: TDateTime;
var
  FS: TFormatSettings;
begin
  FS := TFormatSettings.Create;
  FS.DateSeparator := '/';
  FS.ShortDateFormat := 'dd/mm/yyyy';

  if not TryStrToDate(Trim(Form1.RecSaisieDate.Text), Result, FS) then
    raise Exception.Create('Date invalide dans RecSaisieDate. Format attendu: jj/mm/aaaa');
end;

 procedure FiltrerParDate(const ChampDate: string);
var
  vsql: string;
  D: TDateTime;
begin
  // 🔹 Récupération de la date depuis l’UI
  D := GetSelectedDateFromUI;

  // 🔹 Requête de base
  vsql :=
    'SELECT * ' +
    'FROM Production p ' +
    'LEFT JOIN production_complement pc ON p.Attest = pc.id_attest ' +
    'WHERE CAST(p.' + ChampDate + ' AS date) = ?';

  // 🔹 Ajout du filtre Login si coché
  if Form1.UserCheckBox.Checked then
    vsql := vsql + ' AND p.Login = ?';

  // 🔹 Exécution ADO
  with DataModule2.ADOQuery_Production1 do
  begin
    Close;
    SQL.Clear;
    SQL.Text := vsql;

    // IMPORTANT pour les paramètres "?"
    Parameters.Clear;
    ParamCheck := True;

    // 1️⃣ Paramètre DATE (toujours présent)
    Parameters.CreateParameter('', ftDate, pdInput, 0, D);

    // 2️⃣ Paramètre LOGIN (uniquement si checkbox cochée)
    if Form1.UserCheckBox.Checked then
      Parameters.CreateParameter('', ftString, pdInput, 50, Form1.FCurrentLogin);

    Open;
    Form1.MajNbreLignes;

  end;
end;

procedure TForm1.ReappliquerDernierFiltre;
begin
  if Trim(FLastDateField) = '' then
    FLastDateField := 'Date_Expir'; // par défaut

  // Si filtre login demandé mais pas connecté => on enlève le check
  if UserCheckBox.Checked and (Trim(FCurrentLogin) = '') then
  begin
    UserCheckBox.Checked := False;
    ShowMessage('Veuillez vous connecter pour filtrer par Login.');
  end;

  FiltrerParDate(FLastDateField);
end;
procedure TForm1.UserCheckBoxClick(Sender: TObject);
begin
ReappliquerDernierFiltre;
end;

procedure ChargerProductionDuJour;
begin
  FiltrerParDate('Date_Expir'); // par défaut au démarrage: Expiration
end;



function GetServerDate: TDateTime;
var
  RS: _Recordset;
  V: Variant;
begin
  RS := DataModule2.ADOConnection1.Execute(
    'SELECT CONVERT(date, GETDATE()) AS ServerDate'
  );
  V := RS.Fields[0].Value;
  Result := VarToDateTime(V);
end;
procedure TForm1.AdvGlassButton1Click(Sender: TObject);
begin
  with DataModule3.ADOQueryLogin do
  begin
    Close;
    SQL.Clear;

    SQL.Text :=
      'SELECT COUNT(*) AS Cnt ' +
      'FROM dbo._Connexion ' +
      'WHERE Login_Op COLLATE Latin1_General_CI_AS = ? ' +
      '  AND PW       COLLATE Latin1_General_CI_AS = ?';

    Parameters.Clear;
    ParamCheck := True;

    Parameters.CreateParameter('', ftString, pdInput, 50, Trim(XLogin.Text));
    Parameters.CreateParameter('', ftString, pdInput, 50, Trim(XMotDePasse.Text));

    Open;
    MajNbreLignes;
    if FieldByName('Cnt').AsInteger = 1 then
    begin
     /// AdvGlassButton1.BackColor := clLime;

      // mémorise le login validé (normalisé)
      FCurrentLogin := Trim(XLogin.Text);

      UserCheckBox.Enabled := True;

      if UserCheckBox.Checked then
        ReappliquerDernierFiltre;

      ShowMessage('Accès autorisé. Bienvenue ' + FCurrentLogin);
    end
    else
    begin
    ///  AdvGlassButton1.BackColor := clRed;
      ShowMessage('Identifiants incorrects');
    end;

    Close;
  end;
end;
procedure TForm1.DeconnexionClick(Sender: TObject);
begin
  FCurrentLogin := '';

  XLogin.Enabled := True;
  XMotDePasse.Enabled := True;
  XLogin.Text := '';
  XMotDePasse.Text := '';

  // soit tu laisses cochée (et Reappliquer va la décocher car pas connecté)
  // soit tu décoches directement
  // UserCheckBox.Checked := False;

  ReappliquerDernierFiltre;  // recharge sans filtre login
end;

procedure TForm1.AdvGlass_RechercheClick(Sender: TObject);
var
  colonnes, search, sqlGlobal, tonFiltre: string;
begin

  Screen.Cursor := crHourGlass;
  Application.ProcessMessages;

  try
    // 🔹 Définition explicite des colonnes

    Application.ProcessMessages;

    colonnes :=
      'p1.Attest, p1.Assure, p1.Matricule, p1.Police, p1.Date_Effet, p1.Date_Expir, MT_Attest,p1.Le, ' +
      'p1.TelSsc, p1.Famille, p1.Reglement, p1.Esp, p1.Cie, p1.CinSsc, ' +
      'p2.Id_Attest, p2.Marque';


    Application.ProcessMessages;

    // 🔹 Normalisation des dates si un seul champ est rempli

    if (Trim(CxComboBox_Expir1.Text) = '') and (Trim(CxComboBox_Expir2.Text) <> '') then
      CxComboBox_Expir1.Text := CxComboBox_Expir2.Text;
    if (Trim(CxComboBox_Effet1.Text) = '') and (Trim(CxComboBox_Effet2.Text) <> '') then
      CxComboBox_Effet1.Text := CxComboBox_Effet2.Text;
    if (Trim(CxComboBox_Le1.Text) = '') and (Trim(CxComboBox_Le2.Text) <> '') then
      CxComboBox_Le1.Text := CxComboBox_Le2.Text;

    if AdvOfficeRadioGroup1.ItemIndex < 0 then
    begin
      AdvOfficeRadioGroup1.ItemIndex := 0;
      CxComboBox_Expir1.Text := DateToStr(Date);
    end;

    if (Trim(CxComboBox_Expir1.Text) = '') and (Trim(CxComboBox_Expir2.Text) = '') and
       (Trim(CxComboBox_Effet1.Text) = '') and (Trim(CxComboBox_Effet2.Text) = '') and
       (Trim(CxComboBox_Le1.Text) = '') and (Trim(CxComboBox_Le2.Text) = '') and
       (Length(Trim(CxComboBox_Libelle.Text)) <= 3) then
    begin
      AdvOfficeRadioGroup1.ItemIndex := 0;
      CxComboBox_Expir1.Text := DateToStr(Date);
    end;


    Application.ProcessMessages;

    // 🔹 Construction du filtre SQL selon la sélection utilisateur

    case AdvOfficeRadioGroup1.ItemIndex of
      0: // Filtre par Date_Expir
        tonFiltre := 'p1.Date_Expir BETWEEN CAST(''' + Trim(CxComboBox_Expir1.Text) + ''' AS DATETIME) AND ' +
                     'CAST(''' + Trim(CxComboBox_Expir2.Text) + ''' AS DATETIME)';
      1: // Filtre par Date_Effet
        tonFiltre := 'p1.Date_Effet BETWEEN CAST(''' + Trim(CxComboBox_Effet1.Text) + ''' AS DATETIME) AND ' +
                     'CAST(''' + Trim(CxComboBox_Effet2.Text) + ''' AS DATETIME)';
      2: // Filtre par champ "Le"
        tonFiltre := 'p1.Le BETWEEN CAST(''' + Trim(CxComboBox_Le1.Text) + ''' AS DATETIME) AND ' +
                     'CAST(''' + Trim(CxComboBox_Le2.Text) + ''' AS DATETIME)';
      3: // Recherche textuelle
        begin
          search := '%' + StringReplace(CxComboBox_Libelle.Text, ' ', '', [rfReplaceAll]) + '%';
          tonFiltre :=
            'REPLACE(p1.Assure, '' '', '''') LIKE ''' + search + ''' OR ' +
            'REPLACE(p1.Matricule, '' '', '''') LIKE ''' + search + ''' OR ' +
            'REPLACE(p1.Police, '' '', '''') LIKE ''' + search + ''' OR ' +
            'REPLACE(p1.Attest, '' '', '''') LIKE ''' + search + ''' OR ' +
            'REPLACE(p1.TelSsc, '' '', '''') LIKE ''' + search + ''' OR ' +
            'REPLACE(p1.Famille, '' '', '''') LIKE ''' + search + '''';
        end;
    end;


    Application.ProcessMessages;

    // 🔹 Construction de la requête SQL finale avec tri
    sqlGlobal :=
      'SELECT TOP 100 PERCENT ' + colonnes + ' ' +
      'FROM production p1 ' +
      'LEFT JOIN Production_complement p2 ON p1.Attest = p2.Id_Attest ' +
      'WHERE ' + tonFiltre + ' ' +
      'ORDER BY p1.Date_Expir DESC';


    Application.ProcessMessages;

    // 🔹 Exécution de la requête dans ADOQuery
    with DataModule2.ADOQuery_Production1 do
    begin
      DisableControls;
      try
        SQL.Clear;
        SQL.Text := sqlGlobal;
        Clipboard.AsText := SQL.Text; // Pour débogage
        Close;

        Application.ProcessMessages;
        Open;
        MajNbreLignes;
      finally
        EnableControls;
      end;
    end;


    Application.ProcessMessages;

  finally
    Sleep(200); // Petite pause pour laisser voir 100%

    Screen.Cursor := crDefault;
  end;
end;


procedure TForm1.AdvOfficeRadioGroup2Click(Sender: TObject);

var
  Reponse: Integer;
begin
  case AdvOfficeRadioGroup2.ItemIndex of

    0: // Affaire Nouvelle Initiale
    begin
      Reponse := MessageDlg('Voulez-vous vraiment créer une nouvelle attestation ?', mtConfirmation, [mbYes, mbNo], 0);
      if Reponse = mrYes then
      begin
        ModeSaisie := 'INSERT';
        XInit_Production;
        XInit_Complement;
        ActiverChampsSaisie(True);
        XAttest.SetFocus;
        ShowMessage('🟢 Mode : Nouvelle Attestation (INSERT)');
      end;
    end;

    1..5: // INSERT
    begin
      ModeSaisie := 'INSERT';
      ActiverChampsSaisie(True);
      ShowMessage('🟢 Mode : Insertion (Affaire Nouvelle / Avenant / Renouvellement / Changement / Résiliation)');
    end;

    6..8: // MODIFICATION
    begin
      ModeSaisie := 'MODIF';
      ActiverChampsSaisie(True);
      ShowMessage('🟡 Mode : Modification / Annulation / Sans Effet');
    end;

    9: // SUPPRESSION
    begin
      ModeSaisie := 'SUPPR';
      ActiverChampsSaisie(False);
      ShowMessage('🔴 Mode : Suppression');
    end;

  else
    ModeSaisie := '';
    ShowMessage('❓ Option non reconnue.');
  end;
end;


procedure TForm1.BtnExpirationClick(Sender: TObject);
begin
  FLastDateField := 'Date_Expir';
  ReappliquerDernierFiltre;
end;

procedure TForm1.BtnEffetClick(Sender: TObject);
begin
  FLastDateField := 'Date_Effet';
  ReappliquerDernierFiltre;
end;


procedure TForm1.BtnLeClick(Sender: TObject);
begin
  FLastDateField := 'Le';
  ReappliquerDernierFiltre;
end;


procedure TForm1.BtnAjoutClick(Sender: TObject);
begin
  FLastDateField := 'Date_Ajout';
  ReappliquerDernierFiltre;
end;


procedure TForm1.BtnOperationClick(Sender: TObject);
begin
  FLastDateField := 'Date_Operation';
  ReappliquerDernierFiltre;
end;

procedure TForm1.BtnSMSClick(Sender: TObject);
var
  FN: string;
begin
  FN := TPath.Combine(
          TPath.GetDocumentsPath,
          'SMS_Production_' + FormatDateTime('yyyymmdd_hhnnss', Now) + '.csv'
        );

  ExportSelectedRowsToCSV(cxGrid1DBTableView1, FN, 'SMS');
end;

procedure TForm1.BtnWhatsAppClick(Sender: TObject);
var
  FN: string;
begin
  FN := TPath.Combine(
          TPath.GetDocumentsPath,
          'WA_Production_' + FormatDateTime('yyyymmdd_hhnnss', Now) + '.csv'
        );

  ExportSelectedRowsToCSV(cxGrid1DBTableView1, FN, 'WHATSAPP');
end;

procedure TForm1.CSVClick(Sender: TObject);
begin
  ExportSelectionToCSV;
end;

Procedure chargerChamps;
Begin
with Form1,datamodule2 do begin
XAttest.Text          := ADOQuery_Production1.FieldByName('Attest').AsString;
XPolice.Text          := ADOQuery_Production1.FieldByName('Police').AsString;
XCie.Text             := ADOQuery_Production1.FieldByName('Cie').AsString;
XAssure.Text          := ADOQuery_Production1.FieldByName('Assure').AsString;
XLe.Text              := DateToStr(ADOQuery_Production1.FieldByName('Le').AsDateTime);
XDate_Effet.Text      := DateToStr(ADOQuery_Production1.FieldByName('Date_Effet').AsDateTime);
XDate_Expir.Text      := DateToStr(ADOQuery_Production1.FieldByName('Date_Expir').AsDateTime);
XFamille.Text         := ADOQuery_Production1.FieldByName('Famille').AsString;
XFamille_Ref.Text     := ADOQuery_Production1.FieldByName('Famille_Ref').AsString;
XAttest_Def.Text      := ADOQuery_Production1.FieldByName('Attest_Def').AsString;
XTelSsc.Text          := ADOQuery_Production1.FieldByName('TelSsc').AsString;
XMatricule.Text       := ADOQuery_Production1.FieldByName('Matricule').AsString;
XCINSsc.Text          := ADOQuery_Production1.FieldByName('CinSsc').AsString;
XMt_Attest.Text       := FloatToStr(ADOQuery_Production1.FieldByName('Mt_Attest').AsFloat);
XGarantie.Text        := ADOQuery_Production1.FieldByName('Garantie').AsString;
XObservation.Text     := ADOQuery_Production1.FieldByName('Observation').AsString;
XAGR_NUM.Text         := IntToStr(ADOQuery_Production1.FieldByName('AGR_NUM').AsInteger);
XAGR_TYPE.Text        := ADOQuery_Production1.FieldByName('AGR_TYPE').AsString;
XAGR_VILLE.Text       := ADOQuery_Production1.FieldByName('AGR_VILLE').AsString;
XCRM.Text             := ADOQuery_Production1.FieldByName('CRM').AsString;
XConducteur.Text      := ADOQuery_Production1.FieldByName('Conducteur').AsString;

// Depuis ADOQuery_Complement (table production_complement)

XAdresse.Text         := ADOQuery_Production1.FieldByName('Adresse').AsString;
XAgrement.Text        := ADOQuery_Production1.FieldByName('Agrement').AsString;
XAncien_Attest.Text   := ADOQuery_Production1.FieldByName('Ancien_Attest').AsString;
XProfession.Text      := ADOQuery_Production1.FieldByName('Profession').AsString;
XMarque.Text          := ADOQuery_Production1.FieldByName('Marque').AsString;
XVille.Text           := ADOQuery_Production1.FieldByName('Ville').AsString;
XDurée.Text           := ADOQuery_Production1.FieldByName('Durée').AsString;
XHeure_Effet.Text     := ADOQuery_Production1.FieldByName('Heure_Effet').AsString;
XHeure_Expir.Text     := ADOQuery_Production1.FieldByName('Heure_Expir').AsString;
XConvention.Text      := ADOQuery_Production1.FieldByName('Convention').AsString;
XObs_Recu.Text        := ADOQuery_Production1.FieldByName('Obs_Recu').AsString;
XObs1.Text            := ADOQuery_Production1.FieldByName('Obs1').AsString;
XObs2.Text            := ADOQuery_Production1.FieldByName('Obs2').AsString;
XMt_Fract.Text        := FloatToStr(ADOQuery_Production1.FieldByName('Mt_Fract').AsFloat);

// Gestion du champ booléen SMS
if not ADOQuery_Production1.FieldByName('SMS').IsNull then
  XSMS.Checked := ADOQuery_Production1.FieldByName('SMS').AsBoolean
else
  XSMS.Checked := False;
 End
End;

procedure TForm1.cxButton1Click(Sender: TObject);
Var i:Integer;
begin
chargerChamps;

end;


procedure TForm1.cxComboBox_Effet1Exit(Sender: TObject);
var annee,mois,jours:Word;
begin
With CxComboBox_Effet1 Do
if Length(trim(Text))>0
   then begin
   annee:=StrToInt(Copy(Text,7,4));
   mois:=StrToInt(Copy(Text,4,2));
   jours:=StrToInt(Copy(Text,1,2));
   If Not IsValidDate(annee, mois, jours) Then SetFocus else Properties.Items.Add(Text);
   end
end;

procedure TForm1.cxComboBox_Effet2Exit(Sender: TObject);
var annee,mois,jours:Word;
begin
With CxComboBox_Effet2 Do
if Length(trim(Text))>0
   then begin
   annee:=StrToInt(Copy(Text,7,4));
   mois:=StrToInt(Copy(Text,4,2));
   jours:=StrToInt(Copy(Text,1,2));
   If Not IsValidDate(annee, mois, jours) Then SetFocus else Properties.Items.Add(Text);
   end
end;

procedure TForm1.cxComboBox_Expir1Exit(Sender: TObject);
var annee,mois,jours:Word;
begin
With CxComboBox_Expir1 Do
if Length(trim(Text))>0
   then begin
   annee:=StrToInt(Copy(Text,7,4));
   mois:=StrToInt(Copy(Text,4,2));
   jours:=StrToInt(Copy(Text,1,2));
   If Not IsValidDate(annee, mois, jours) Then SetFocus else Properties.Items.Add(Text);
   end
end;
procedure TForm1.cxComboBox_Expir2Exit(Sender: TObject);
var annee,mois,jours:Word;
begin
With CxComboBox_Expir2 Do
if Length(trim(Text))>0
   then begin
   annee:=StrToInt(Copy(Text,7,4));
   mois:=StrToInt(Copy(Text,4,2));
   jours:=StrToInt(Copy(Text,1,2));
   If Not IsValidDate(annee, mois, jours) Then SetFocus else Properties.Items.Add(Text);
   end
end;
procedure TForm1.cxComboBox_Le1Exit(Sender: TObject);
var annee,mois,jours:Word;
begin
With CxComboBox_Le1 Do
if Length(trim(Text))>0
   then begin
   annee:=StrToInt(Copy(Text,7,4));
   mois:=StrToInt(Copy(Text,4,2));
   jours:=StrToInt(Copy(Text,1,2));
   If Not IsValidDate(annee, mois, jours) Then SetFocus else Properties.Items.Add(Text);
   end
end;

procedure TForm1.cxComboBox_Le2Exit(Sender: TObject);
var annee,mois,jours:Word;
begin
With CxComboBox_Le2 Do
if Length(trim(Text))>0
   then begin
   annee:=StrToInt(Copy(Text,7,4));
   mois:=StrToInt(Copy(Text,4,2));
   jours:=StrToInt(Copy(Text,1,2));
   If Not IsValidDate(annee, mois, jours) Then SetFocus else Properties.Items.Add(Text);
   end
end;

procedure TForm1.cxComboBox_LibelleExit(Sender: TObject);
begin
With CxComboBox_Libelle Do
Properties.Items.Add(Text);
end;




procedure TForm1.XlsClick(Sender: TObject);
 var
  FN: string;
begin
  FN := TPath.Combine(TPath.GetDocumentsPath,
        'Export_Production_' + FormatDateTime('yyyymmdd_hhnnss', Now) + '.xls');

  // selon DevExpress, la fonction peut s’appeler ExportGridToXLSX
  ExportGridToExcel(FN, cxGrid1, True, True, True, 'xls');

  ShowMessage('Export terminé : ' + FN);
end;


procedure TForm1.XlsxClick(Sender: TObject);
 var
  FN: string;
begin
  FN := TPath.Combine(TPath.GetDocumentsPath,
        'Export_Production_' + FormatDateTime('yyyymmdd_hhnnss', Now) + '.xls');

  // selon DevExpress, la fonction peut s’appeler ExportGridToXLSX
  ExportGridToXlsx(FN, cxGrid1, True, True, True, 'xls');

  ShowMessage('Export terminé : ' + FN);
end;


procedure TForm1.XEditKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if (Key = VK_RETURN) or (Key = VK_TAB) then
  begin
    Perform(WM_NEXTDLGCTL, 0, 0); // passer au prochain champ selon TabOrder
    Key := 0; // consommer la touche
  end;
end;


procedure TForm1.FormCreate(Sender: TObject);
var
  D: TDateTime;
begin
  D := GetServerDate;
  RecSaisieDate.Text := FormatDateTime('dd/mm/yyyy', D);

  ChargerProductionDuJour; // remplit le cxGrid dès le lancement


  // Navigation fluide → tous les XEdit auront le même OnKeyDown
  XAssure.OnKeyDown          := XEditKeyDown;
  XFamille.OnKeyDown         := XEditKeyDown;
  XFamille_Ref.OnKeyDown     := XEditKeyDown;
  XProfession.OnKeyDown      := XEditKeyDown;
  XCinSsc.OnKeyDown          := XEditKeyDown;
  XConducteur.OnKeyDown      := XEditKeyDown;
  XTelSsc.OnKeyDown          := XEditKeyDown;
  XMatricule.OnKeyDown       := XEditKeyDown;
  XMarque.OnKeyDown          := XEditKeyDown;
  XAgrement.OnKeyDown        := XEditKeyDown;
  XAGR_NUM.OnKeyDown         := XEditKeyDown;
  XAGR_TYPE.OnKeyDown        := XEditKeyDown;
  XAGR_VILLE.OnKeyDown       := XEditKeyDown;
  XAdresse.OnKeyDown         := XEditKeyDown;
  XVille.OnKeyDown           := XEditKeyDown;
  XGarantie.OnKeyDown        := XEditKeyDown;
  XConvention.OnKeyDown      := XEditKeyDown;
  XObservation.OnKeyDown     := XEditKeyDown;
  XObs_Recu.OnKeyDown        := XEditKeyDown;
  XObs1.OnKeyDown            := XEditKeyDown;
  XObs2.OnKeyDown            := XEditKeyDown;
  XCie.OnKeyDown             := XEditKeyDown;
  XLibCie.OnKeyDown          := XEditKeyDown;
  XLe.OnKeyDown              := XEditKeyDown;
  XDurée.OnKeyDown           := XEditKeyDown;
  XDate_Effet.OnKeyDown      := XEditKeyDown;
  XHeure_Effet.OnKeyDown     := XEditKeyDown;
  XPeriode.OnKeyDown         := XEditKeyDown;
  XDate_Expir.OnKeyDown      := XEditKeyDown;
  XHeure_Expir.OnKeyDown     := XEditKeyDown;
  XNbreJrs.OnKeyDown         := XEditKeyDown;
  XAttest.OnKeyDown          := XEditKeyDown;
  XPolice.OnKeyDown          := XEditKeyDown;
  XMt_Attest.OnKeyDown       := XEditKeyDown;
  XCRM.OnKeyDown             := XEditKeyDown;
  XMt_Fract.OnKeyDown        := XEditKeyDown;
  XAttest_Def.OnKeyDown      := XEditKeyDown;
  XAncien_Attest.OnKeyDown   := XEditKeyDown;

  // Les boutons aussi → si tu veux ENTER pour activer le bouton :
  BtnEnregistrer.OnKeyDown        := XEditKeyDown;
  BtnNePasEnregistrer.OnKeyDown   := XEditKeyDown;
  BtnVider.OnKeyDown              := XEditKeyDown;


end;
procedure TForm1.XAncien_AttestKeyDown(Sender: TObject; var Key: Word; Shift: TShiftState);
begin
  if (Key = VK_RETURN) or (Key = VK_TAB) then
  begin
    XAssure.SetFocus; // 🔄 revient au début du cycle
    Key := 0;
  end;
end;
procedure TForm1.DefinirOrdreSaisie;
begin
  // 🔹 Ordre de navigation → suivant ta liste :

  XAssure.TabOrder          := 0;
  XFamille.TabOrder         := 1;
  XFamille_Ref.TabOrder     := 2;
  XProfession.TabOrder      := 3;
  XCinSsc.TabOrder          := 4;
  XConducteur.TabOrder      := 5;
  XTelSsc.TabOrder          := 6;
  XMatricule.TabOrder       := 7;
  XMarque.TabOrder          := 8;
  XAgrement.TabOrder        := 9;
  XAGR_NUM.TabOrder         := 10;
  XAGR_TYPE.TabOrder        := 11;
  XAGR_VILLE.TabOrder       := 12;
  XAdresse.TabOrder         := 13;
  XVille.TabOrder           := 14;
  XGarantie.TabOrder        := 15;
  XConvention.TabOrder      := 16;
  XObservation.TabOrder     := 17;
  XObs_Recu.TabOrder        := 18;
  XObs1.TabOrder            := 19;
  XObs2.TabOrder            := 20;
  XCie.TabOrder             := 21;
  XLibCie.TabOrder          := 22;
  XLe.TabOrder              := 23;
  XDurée.TabOrder           := 24;
  XDate_Effet.TabOrder      := 25;
  XHeure_Effet.TabOrder     := 26;
  XPeriode.TabOrder         := 27;
  XDate_Expir.TabOrder      := 28;
  XHeure_Expir.TabOrder     := 29;
  XNbreJrs.TabOrder         := 30;
  XAttest.TabOrder          := 31;
  XPolice.TabOrder          := 32;
  XMt_Attest.TabOrder       := 33;
  XCRM.TabOrder             := 34;
  XMt_Fract.TabOrder        := 35;
  XAttest_Def.TabOrder      := 36;
  XAncien_Attest.TabOrder   := 37;



  XAncien_Attest.OnKeyDown := XAncien_AttestKeyDown;



end;


procedure TForm1.RecupererFamille(const Famille: string; const FamilleRef: string);
begin
  // 🔹 Ouvrir le ADOQueryFamille avec le filtre Famille (+ Famille_Ref si spécifié)
  with DataModule2.ADOQueryFamille do
  begin
    Close;
    SQL.Clear;
    SQL.Add('SELECT * FROM Production ');
    SQL.Add('LEFT JOIN production_complement ON Production.attest = production_complement.id_attest ');
    SQL.Add('WHERE Famille = :fam');

    // Si FamilleRef est différent de '*', on ajoute le filtre sur Famille_Ref
    if FamilleRef <> '*' then
      SQL.Add('AND Famille_Ref = :famref');

    Parameters.ParamByName('fam').Value := Famille;
    if FamilleRef <> '*' then
      Parameters.ParamByName('famref').Value := FamilleRef;

    Open;
  end;


  // 🔹 Mettre à jour le combo TFamille_Ref
  form1.TFamille_Ref.Properties.Items.Clear;

  // Ajouter d’abord l’option générique '*'
  form1.TFamille_Ref.Properties.Items.Add('*');

  // Remplir avec les Famille_Ref DISTINCT trouvés
  DataModule2.ADOQueryFamille.First;
  while not DataModule2.ADOQueryFamille.Eof do
  begin
    var vRef := Trim(DataModule2.ADOQueryFamille.FieldByName('Famille_Ref').AsString);
    if (vRef <> '') and (form1.TFamille_Ref.Properties.Items.IndexOf(vRef) = -1) then
    begin
      form1.TFamille_Ref.Properties.Items.Add(vRef);
    end;
    DataModule2.ADOQueryFamille.Next;
  end;

  // Sélectionner par défaut la première valeur ('*')
  if form1.TFamille_Ref.Properties.Items.Count > 0 then
    form1.TFamille_Ref.ItemIndex := 0;
end;


 function GetColonnesJointure: string;
var
  q: TADOQuery;
begin
  Result := '';
  q := TADOQuery.Create(nil);
  try
    q.Connection := DataModule2.ADOConnection1; // 🔁 adapte selon ton DataModule

    q.SQL.Text :=
      'DECLARE @colonnes AS NVARCHAR(MAX) = ''''; ' +
      'SELECT @colonnes = STRING_AGG(' +
      '  CASE ' +
      '    WHEN t.name = ''production'' THEN ''p1.'' + c.name ' +
      '    WHEN t.name = ''Production_complement'' THEN ''p2.'' + c.name ' +
      '  END, '', '') ' +
      'FROM sys.columns c ' +
      'JOIN sys.tables t ON c.object_id = t.object_id ' +
      'WHERE t.name IN (''production'', ''Production_complement''); ' +
      'SELECT @colonnes AS ColonnesPourSelect;';

    q.Open;

    if not q.Eof then
      Result := q.FieldByName('ColonnesPourSelect').AsString;

  finally
    q.Free;
  end;


end;




procedure TForm1.cxGrid1DBTableView1FocusedRecordChanged(
  Sender: TcxCustomGridTableView;
  APrevFocusedRecord, AFocusedRecord: TcxCustomGridRecord;
  ANewItemRecordFocusingChanged: Boolean);

var
  dataSetProduction: TDataSet;
  FamilleActuelle, attest: string;

  // Fonction locale sécurisée pour lire une valeur de champ
  function SafeGridValue(GridView: TcxGridDBTableView; const AFieldName: string): Variant;
  begin
    if (AFocusedRecord = nil) or
       (AFocusedRecord.Values[GridView.GetColumnByFieldName(AFieldName).Index] = Null) then
      Result := ''
    else
      Result := AFocusedRecord.Values[GridView.GetColumnByFieldName(AFieldName).Index];
  end;

begin





  // ⭕ Récupérer le Dataset principal
  dataSetProduction := DataModule2.ADOQuery_Production1;

  // ⭕ Vérifier que le dataset est actif et non vide
  if not dataSetProduction.Active or dataSetProduction.IsEmpty then
    Exit;

  // ⭕ Récupérer la valeur du champ "Famille" sur la ligne courante
  FamilleActuelle := Trim(SafeGridValue(Sender as TcxGridDBTableView, 'Famille'));

  // ⭕ Si on est sur la page "Famille", on met à jour cxGrid5
  if (Form1.AdvOfficePager3.ActivePage = Form1.AdvOfficePageFamille) then
  begin
    if FamilleActuelle <> '' then
    begin
      // ✅ Cas où "Famille" est renseignée → charger les données dans ADOQueryFamille
      RecupererFamille(FamilleActuelle, '*');

      // ✅ Forcer le rafraîchissement de cxGrid5
      DataModule2.ADOQueryFamille.DisableControls;
      try
        DataModule2.ADOQueryFamille.Refresh; // Remet à jour les données
      finally
        DataModule2.ADOQueryFamille.EnableControls;
      end;

      // ✅ Mettre à jour le label et le combo
      TFamille.Caption := FamilleActuelle;
      // Si tu veux : recharger TFamille_Ref.Items ici aussi si nécessaire
    end
    else
    begin
      // ⚠ Cas où "Famille" est vide → on vide la grille et les contrôles
      TFamille.Caption := '';
      TFamille_Ref.Properties.Items.Clear;

      // On vide manuellement la grid5
      cxGrid5DBTableView1.DataController.RecordCount := 0;
      cxGrid5DBTableView1.DataController.ClearDetails;

      // Remise à zéro du compteur
      NbreCxGrid5.Caption := '0';
    end;
  end;

  // ⭕ Gestion du filtrage sur cxGrid2
  if cxGrid1DBTableView1.DataController.RecordCount > 0 then
  begin
    attest := SafeGridValue(Sender as TcxGridDBTableView, 'Attest');

    cxGrid2DBTableView1.DataController.Filter.BeginUpdate;
    try
      cxGrid2DBTableView1.DataController.Filter.Root.Clear;
      cxGrid2DBTableView1.DataController.Filter.Root.AddItem(
        cxGrid2DBTableView1.GetColumnByFieldName('cle'), foEqual, attest, attest);
      cxGrid2DBTableView1.DataController.Filter.Active := True;
    finally
      cxGrid2DBTableView1.DataController.Filter.EndUpdate;
    end;
  end;

  // ⭕ Mettre à jour les XEdit
  XAdresse.Text         := SafeGridValue(Sender as TcxGridDBTableView, 'Adresse');
  XAgr_Num.Text         := SafeGridValue(Sender as TcxGridDBTableView, 'Agr_Num');
  XAgr_Type.Text        := SafeGridValue(Sender as TcxGridDBTableView, 'Agr_Type');
  XAgr_Ville.Text       := SafeGridValue(Sender as TcxGridDBTableView, 'Agr_Ville');
  XAgrement.Text        := SafeGridValue(Sender as TcxGridDBTableView, 'Agrement');
  XAncien_Attest.Text   := SafeGridValue(Sender as TcxGridDBTableView, 'Ancien_Attest');
  XAssure.Text          := SafeGridValue(Sender as TcxGridDBTableView, 'Assure');
  XAttest_Def.Text      := SafeGridValue(Sender as TcxGridDBTableView, 'Attest_Def');
  XAttest.Text          := SafeGridValue(Sender as TcxGridDBTableView, 'Attest');
  XCINSsc.Text          := SafeGridValue(Sender as TcxGridDBTableView, 'CINSsc');
  XConducteur.Text      := SafeGridValue(Sender as TcxGridDBTableView, 'Conducteur');
  XConvention.Text      := SafeGridValue(Sender as TcxGridDBTableView, 'Convention');
  XCRM.Text             := SafeGridValue(Sender as TcxGridDBTableView, 'CRM');
  XDate_Effet.Text      := SafeGridValue(Sender as TcxGridDBTableView, 'Date_Effet');
  XDate_Expir.Text      := SafeGridValue(Sender as TcxGridDBTableView, 'Date_Expir');
  XDurée.Text           := SafeGridValue(Sender as TcxGridDBTableView, 'Durée');
  XFamille_Ref.Text     := SafeGridValue(Sender as TcxGridDBTableView, 'Famille_Ref');
  XFamille.Text         := SafeGridValue(Sender as TcxGridDBTableView, 'Famille');
  XGarantie.Text        := SafeGridValue(Sender as TcxGridDBTableView, 'Garantie');
  XHeure_Effet.Text     := SafeGridValue(Sender as TcxGridDBTableView, 'Heure_Effet');
  XHeure_Expir.Text     := SafeGridValue(Sender as TcxGridDBTableView, 'Heure_Expir');
  XLe.Text              := SafeGridValue(Sender as TcxGridDBTableView, 'Le');
  XMarque.Text          := SafeGridValue(Sender as TcxGridDBTableView, 'Marque');
  XMatricule.Text       := SafeGridValue(Sender as TcxGridDBTableView, 'Matricule');
  XMt_Attest.Text       := SafeGridValue(Sender as TcxGridDBTableView, 'Mt_Attest');
  XMt_Fract.Text        := SafeGridValue(Sender as TcxGridDBTableView, 'Mt_Fract');
  XObs_Recu.Text        := SafeGridValue(Sender as TcxGridDBTableView, 'Obs_Recu');
  XObs1.Text            := SafeGridValue(Sender as TcxGridDBTableView, 'Obs1');
  XObs2.Text            := SafeGridValue(Sender as TcxGridDBTableView, 'Obs2');
  XObservation.Text     := SafeGridValue(Sender as TcxGridDBTableView, 'Observation');
  XPolice.Text          := SafeGridValue(Sender as TcxGridDBTableView, 'Police');
  XProfession.Text      := SafeGridValue(Sender as TcxGridDBTableView, 'Profession');
  XTelSsc.Text          := SafeGridValue(Sender as TcxGridDBTableView, 'TelSsc');
  XVille.Text           := SafeGridValue(Sender as TcxGridDBTableView, 'Ville');
  XCie.Text             := SafeGridValue(Sender as TcxGridDBTableView, 'Cie');

  // ⭕ Gestion du champ booléen SMS
  try
    XSMS.Checked := VarIsType(SafeGridValue(Sender as TcxGridDBTableView, 'SMS'), varBoolean) and
                    SafeGridValue(Sender as TcxGridDBTableView, 'SMS');
  except
    XSMS.Checked := False;
  end;

end;



procedure TForm1.RendreBoutonsNavigables;
begin
  BtnEnregistrer.TabStop := True;
  BtnNePasEnregistrer.TabStop := True;
  BtnVider.TabStop := True;
end;
procedure TForm1.FormShow(Sender: TObject);

begin
  // 🔹 1️⃣ Désactiver les champs de saisie par défaut (lecture seule au démarrage)
   ActiverChampsSaisie(False);    // on désactive au début
  DefinirOrdreSaisie;            // on définit le cycle de tabulation
   RendreBoutonsNavigables; // ✅ pour cycle complet
  // 🔹 2️⃣ Si ADOQuery_Production1 contient des données → synchroniser cxGrid5
  if (DataModule2.ADOQuery_Production1.Active) and (DataModule2.ADOQuery_Production1.RecordCount > 0) then
  begin
    // ✅ Forcer la sélection de la première ligne de cxGrid1
    cxGrid1DBTableView1.Controller.FocusedRecordIndex := 0;

    // ✅ Forcer l'appel de FocusedRecordChanged pour synchroniser Famille / cxGrid5
    cxGrid1DBTableView1FocusedRecordChanged(
      cxGrid1DBTableView1,                      // Sender
      nil,                                      // APrevFocusedRecord
      cxGrid1DBTableView1.Controller.FocusedRecord, // AFocusedRecord
      False                                     // ANewItemRecordFocusingChanged
    );
  end;
end;

 procedure ActiverRecherche(Actif: Boolean);
begin
with form1 do begin
  cxComboBox_Expir1.Enabled := Actif;
  cxComboBox_Expir2.Enabled := Actif;
  cxComboBox_Effet1.Enabled := Actif;
  cxComboBox_Effet2.Enabled := Actif;
  cxComboBox_Le1.Enabled := Actif;
  cxComboBox_Le2.Enabled := Actif;
end;
end;
procedure VérifierConnexion;
var
  loginOK: Boolean;
begin
With Form1 Do Begin
  // Connexion SQL pour vérification
  with DataModule3.ADOQueryLogin do
  begin
    Close;
    SQL.Text := 'SELECT COUNT(*) FROM dbo_Connexion WHERE Login_Op = :login AND PW = :pw';
    Parameters.ParamByName('login').Value := XLogin.Text;
    Parameters.ParamByName('pw').Value := XMotDePasse.Text;
    Open;
    loginOK := Fields[0].AsInteger = 1;
    Close;
  end;

  // Comportement selon résultat
  if loginOK then
  begin
    SMBox2.Color := clLime;  // ✅ Vert
    // Activer composants
    AdvOfficeRadioGroup2.Enabled := True;
    BtnEnregistrer.Enabled := True;
    cxGrid1.Enabled := True;
    ActiverChampsSaisie(True);
 //   ActiverXAdvEdit(True);
    ActiverRecherche(True);
  end
  else
  begin
    SMBox2.Color := clRed;  // ❌ Rouge
    // Désactiver tout sauf la recherche
    AdvOfficeRadioGroup2.Enabled := False;
    BtnEnregistrer.Enabled := False;
    cxGrid1.Enabled := True;
    ActiverChampsSaisie(False);
   // ActiverXAdvEdit(False);
    ActiverRecherche(True);
  end;
end;
end;


procedure TForm1.ConnexionClick(Sender: TObject);
begin
  with DataModule3.ADOQueryLogin do
  begin
    Close;
    SQL.Clear;
    SQL.Text :=
      'SELECT TOP 1 Login_Op ' +
      'FROM dbo._Connexion ' +
      'WHERE Login_Op = :login AND PW = :pw';

    Parameters.ParamByName('login').Value := Trim(XLogin.Text);
    Parameters.ParamByName('pw').Value    := Trim(XMotDePasse.Text);

    Open;

    // 🔹 Si une ligne existe → accès autorisé
    if not IsEmpty then
    begin
      ShowMessage('🔓 Accès autorisé. Bienvenue ' + XLogin.Text);

      SMBox2.Color := clLime; // ✅ Vert

      // 🔓 Déverrouillage des composants
      AdvOfficeRadioGroup2.Enabled := True;
      XAssure.Enabled              := True;
      XAttest.Enabled              := True;
      XObservation.Enabled         := True;

      cxGrid1.Enabled := True; // navigation uniquement
      cxGrid1DBTableView1.OptionsData.Editing := False;

      // 🔒 Désactiver login après succès
      XLogin.Enabled     := False;
      XMotDePasse.Enabled:= False;
      Connexion.Enabled := False;
    end
    else
    begin
      SMBox2.Color := clRed; // ❌ Rouge
      ShowMessage('❌ Identifiants incorrects');
    end;

    Close;
  end;
end;




end.
