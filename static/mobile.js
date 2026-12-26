(function(){
  const translations = {
    en:{workspace:"WORKSPACE",dashboard:"Dashboard",members:"Members",financialOperations:"FINANCIAL OPERATIONS",recordContribution:"Record contribution",contributionReports:"Contribution reports",weeklyObligations:"Weekly obligations",loanTracking:"Loan tracking",myOverdues:"My Overdues",overdueManagement:"Overdue Management",applyLoan:"Apply for a loan",loanApplications:"Loan applications",groupFinance:"GROUP FINANCE",openingHistory:"Opening & history",reconciliation:"M-Koba reconciliation",cashMovements:"Cash movements",financialReports:"Financial reports",communication:"COMMUNICATION",notifications:"Notifications",messages:"Messages",emailManagement:"Email management",contributionApprovals:"Contribution approvals",emailLogs:"Email delivery logs",emailTemplates:"Email templates",administration:"ADMINISTRATION",userControl:"User control",groupSettings:"Group settings",importReviews:"Import reviews",clearLoans:"Clear loans",loanReconciliation:"Loan reconciliation",clearMonthlyEntries:"Clear monthly entries",clearAllRecords:"Clear all records",signOut:"Sign out ↗",cooperativeWorkspace:"COOPERATIVE WORKSPACE",memberFinancialServices:"Member & Financial Services",secureWorkspace:"Secure workspace",signInTitle:"VISIONARIES SMART KIKOBA",signInSubtitle:"Savings, lending & financial control",username:"Username",password:"Password / PIN",signIn:"Sign in",secureRoleAccess:"Secure role-based access · Tanzania Shillings (TZS)",home:"Home",accounts:"Accounts",activity:"Activity",alerts:"Alerts",more:"More"},
    sw:{workspace:"ENEO KAZI",dashboard:"Dashibodi",members:"Wanachama",financialOperations:"SHUGHULI ZA FEDHA",recordContribution:"Rekodi mchango",contributionReports:"Ripoti za michango",weeklyObligations:"Majukumu ya wiki",loanTracking:"Ufuatiliaji wa mikopo",myOverdues:"Madeni yangu",overdueManagement:"Usimamizi wa madeni",applyLoan:"Omba mkopo",loanApplications:"Maombi ya mikopo",groupFinance:"FEDHA ZA KIKUNDI",openingHistory:"Salio la mwanzo na historia",reconciliation:"Upatanisho wa M-Koba",cashMovements:"Miamala ya fedha",financialReports:"Ripoti za fedha",communication:"MAWASILIANO",notifications:"Arifa",messages:"Ujumbe",emailManagement:"Usimamizi wa barua pepe",contributionApprovals:"Uidhinishaji wa michango",emailLogs:"Rekodi za barua pepe",emailTemplates:"Miundo ya barua pepe",administration:"USIMAMIZI",userControl:"Usimamizi wa watumiaji",groupSettings:"Mipangilio ya kikundi",importReviews:"Ukaguzi wa uingizaji",clearLoans:"Futa mikopo",loanReconciliation:"Upatanisho wa mikopo",clearMonthlyEntries:"Futa rekodi za mwezi",clearAllRecords:"Futa rekodi zote",signOut:"Toka ↗",cooperativeWorkspace:"MFUMO WA USHIRIKA",memberFinancialServices:"Huduma za Wanachama na Fedha",secureWorkspace:"Eneo salama",signInTitle:"VISIONARIES SMART KIKOBA",signInSubtitle:"Akiba, mikopo na usimamizi wa fedha",username:"Jina la mtumiaji",password:"Nenosiri / PIN",signIn:"Ingia",secureRoleAccess:"Ufikiaji salama kulingana na jukumu · Shilingi za Tanzania (TZS)",home:"Mwanzo",accounts:"Akaunti",activity:"Shughuli",alerts:"Arifa",more:"Zaidi"}
  };
  function applyLanguage(lang){
    const dict=translations[lang]||translations.en;
    document.documentElement.lang=lang;
    document.querySelectorAll("[data-i18n]").forEach(el=>{const key=el.getAttribute("data-i18n");if(dict[key])el.textContent=dict[key];});
    const select=document.getElementById("languageSelect");if(select)select.value=lang;
  }
  window.setKikobaLanguage=function(lang){try{localStorage.setItem("kikoba-language",lang);}catch(e){}applyLanguage(lang);};
  window.toggleKikobaTheme=function(){
    const next=document.documentElement.dataset.theme==="dark"?"light":"dark";
    document.documentElement.dataset.theme=next;
    const icon=document.getElementById("themeIcon");if(icon)icon.textContent=next==="dark"?"☀":"☾";
    try{localStorage.setItem("kikoba-theme",next);}catch(e){}
  };
  window.toggleKikobaMenu=function(){
    const side=document.getElementById("sidebar"),back=document.getElementById("sidebarBackdrop");
    if(!side)return;const open=!side.classList.contains("show");side.classList.toggle("show",open);if(back)back.classList.toggle("show",open);
  };
  window.closeKikobaMenu=function(){const side=document.getElementById("sidebar"),back=document.getElementById("sidebarBackdrop");if(side)side.classList.remove("show");if(back)back.classList.remove("show");};
  try{
    const theme=localStorage.getItem("kikoba-theme");if(theme==="dark"||theme==="light")document.documentElement.dataset.theme=theme;
    const lang=localStorage.getItem("kikoba-language")||"en";applyLanguage(lang);
    const icon=document.getElementById("themeIcon");if(icon)icon.textContent=document.documentElement.dataset.theme==="dark"?"☀":"☾";
  }catch(e){applyLanguage("en");}
})();