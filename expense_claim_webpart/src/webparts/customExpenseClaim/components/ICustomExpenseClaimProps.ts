import { SPHttpClient } from '@microsoft/sp-http';

export interface ICustomExpenseClaimWebPartProps {
  parentListId: string;
  childListId: string;
  
  parentTitleColumn: string;
  parentClaimIdColumn: string;
  parentEmployeeNameColumn: string;
  parentEmployeeEmailColumn: string;
  parentSubmissionTypeColumn: string;
  parentClaimStatusColumn: string;
  parentTotalAmountColumn: string;
  parentSubmissionDateColumn: string;

  // Visibility Toggles
  showParentTitle: boolean;
  showParentSubmissionType: boolean;

  // Defaults configured in Web Part
  defaultClaimStatus: string;
  defaultSubmissionType: string;

  childTitleColumn: string;
  childParentIdColumn: string;
  childClaimIdColumn: string;
  childExpenseDateColumn: string;
  childCategoryColumn: string;
  childDescriptionColumn: string;
  childAmountColumn: string;

  showChildDescription: boolean;
  showChildCategory: boolean;
  showChildExpenseDate: boolean;
}

export interface ICustomExpenseClaimProps {
  spHttpClient: SPHttpClient;
  siteUrl: string;
  userEmail: string;
  userName: string;
  properties: ICustomExpenseClaimWebPartProps;
}
