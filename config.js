// Dropdown choices. Edit, save, then reload the app.
// Renaming a choice does not rename rows already saved in your Excel file.
const BANKS=['BCR','ING','SALT','Revolut'];            // Loans: Bank
const LT=['Nevoi personale','Ipotecar','Card Credit','Descoperit de card'];                  // Loans: Type
const INST=['BCR','SALT','ING','Revolut','Piggy Bank','Titluri de stat'];              // Savings: Institution
const SAVINGS_TYPES=['Deposit','Government Bonds','Cash','Savings account'];      // Savings: Type
const ASSET_TYPES=['Crypto','Stock','ETF','Other'];        // Investments: Type
const TAXES=['Income tax','Health contribution (CASS)','Pension contribution (CAS)','Property tax','Motor vehicle tax','Dividend tax','Capital gains tax','Rental income tax','Other'];            // Taxes: Source
// Expenses: 'Type':'monthly column' (casa, npcc, facturi, crypto; leave others as they are)
const KIND={'Mortgage':'casa','Installments':'npcc','Bills':'facturi','House insurance':'facturi','Car insurance':'facturi','Scooter insurance':'facturi','Personal insurance':'facturi','Pension fund':'crypto','Investments':'crypto','Groceries':'facturi','Clothing':'facturi','Vacation':'facturi','Plane tickets':'facturi','Hotels':'facturi','Dining out':'facturi','Fuel and transport':'facturi','Health':'facturi','Subscriptions':'facturi','Property tax':'facturi','Other':'facturi'};
