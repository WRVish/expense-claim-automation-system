import * as React from 'react';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { ICustomExpenseClaimProps } from './ICustomExpenseClaimProps';
import styles from './CustomExpenseClaim.module.scss';

interface IDetailLine {
  id: number;
  title: string;
  date: string;
  category: string;
  description: string;
  amount: number;
}

interface IClaimSummary {
  Id: number;
  Title: string;
  ClaimID?: string;
  TotalAmount?: number;
  ClaimStatus?: string;
  SubmissionDate?: string;
  Created?: string;
}

interface ICustomExpenseClaimState {
  currentView: 'dashboard' | 'form';
  claims: IClaimSummary[];
  loadingClaims: boolean;

  claimTitle: string;
  submissionType: string;
  detailLines: IDetailLine[];
  
  // New line item inputs
  newTitle: string;
  newDate: string;
  newCategory: string;
  newDescription: string;
  newAmount: string;

  // Metadata & Runtime States
  userId: number | null;
  submissionTypes: string[];
  categories: string[];
  loadingConfig: boolean;
  isSubmitting: boolean;
  submitSuccess: boolean;
  submitError: string | null;
  createdClaimID: string | null;
}

export default class CustomExpenseClaim extends React.Component<ICustomExpenseClaimProps, ICustomExpenseClaimState> {
  private _lineItemIdCounter = 0;

  constructor(props: ICustomExpenseClaimProps) {
    super(props);

    this.state = {
      currentView: 'dashboard',
      claims: [],
      loadingClaims: false,

      claimTitle: '',
      submissionType: '',
      detailLines: [],
      newTitle: '',
      newDate: new Date().toISOString().split('T')[0],
      newCategory: '',
      newDescription: '',
      newAmount: '',
      userId: null,
      submissionTypes: ['Online', 'Offline'],
      categories: ['Travel', 'Food', 'Accommodation', 'Transport', 'Medical', 'Office Supplies', 'Other'],
      loadingConfig: false,
      isSubmitting: false,
      submitSuccess: false,
      submitError: null,
      createdClaimID: null
    };
  }

  public componentDidMount(): void {
    this._resolveUserAndMetadata();
    this._fetchSubmittedClaims();
  }

  public componentDidUpdate(prevProps: ICustomExpenseClaimProps, prevState: ICustomExpenseClaimState): void {
    // If list configuration changed, refresh metadata and claims
    if (
      prevProps.properties.parentListId !== this.props.properties.parentListId ||
      prevProps.properties.childListId !== this.props.properties.childListId ||
      prevProps.properties.parentSubmissionTypeColumn !== this.props.properties.parentSubmissionTypeColumn ||
      prevProps.properties.childCategoryColumn !== this.props.properties.childCategoryColumn
    ) {
      this._resolveUserAndMetadata();
      this._fetchSubmittedClaims();
    }

    // Refresh default selection when changed in properties
    if (prevProps.properties.defaultSubmissionType !== this.props.properties.defaultSubmissionType) {
      this.setState({ submissionType: this.props.properties.defaultSubmissionType });
    }

    // Refresh claims when returning to the dashboard view
    if (prevState.currentView === 'form' && this.state.currentView === 'dashboard') {
      this._fetchSubmittedClaims();
    }
  }

  // Resolve SharePoint User ID and fetch Choice options dynamically
  private _resolveUserAndMetadata(): void {
    const { siteUrl, spHttpClient, properties } = this.props;

    if (!properties.parentListId || !properties.childListId) {
      return;
    }

    this.setState({ loadingConfig: true });

    // 1. Resolve current user ID
    const userUrl = `${siteUrl}/_api/web/currentUser`;
    const userPromise = spHttpClient.get(userUrl, SPHttpClient.configurations.v1)
      .then((res: SPHttpClientResponse) => res.json())
      .then((data: { Id: number }) => data.Id)
      .catch(err => {
        console.error("Error resolving current user ID:", err);
        return null;
      });

    // 2. Fetch Parent Submission Type Choices
    let submissionPromise = Promise.resolve(['Online', 'Offline']);
    if (properties.parentSubmissionTypeColumn) {
      const subUrl = `${siteUrl}/_api/web/lists(guid'${properties.parentListId}')/fields/getByInternalNameOrTitle('${properties.parentSubmissionTypeColumn}')`;
      submissionPromise = spHttpClient.get(subUrl, SPHttpClient.configurations.v1)
        .then((res: SPHttpClientResponse) => res.json())
        .then((data: { Choices?: string[] }) => data.Choices || ['Online', 'Offline'])
        .catch(err => {
          console.warn("Failed to load parent choice fields, using default fallbacks:", err);
          return ['Online', 'Offline'];
        });
    }

    // 3. Fetch Child Category Choices
    let categoryPromise = Promise.resolve(['Travel', 'Food', 'Accommodation', 'Transport', 'Medical', 'Office Supplies', 'Other']);
    if (properties.childCategoryColumn) {
      const catUrl = `${siteUrl}/_api/web/lists(guid'${properties.childListId}')/fields/getByInternalNameOrTitle('${properties.childCategoryColumn}')`;
      categoryPromise = spHttpClient.get(catUrl, SPHttpClient.configurations.v1)
        .then((res: SPHttpClientResponse) => res.json())
        .then((data: { Choices?: string[] }) => data.Choices || ['Travel', 'Food', 'Accommodation', 'Transport', 'Medical', 'Office Supplies', 'Other'])
        .catch(err => {
          console.warn("Failed to load child choice fields, using default fallbacks:", err);
          return ['Travel', 'Food', 'Accommodation', 'Transport', 'Medical', 'Office Supplies', 'Other'];
        });
    }

    Promise.all([userPromise, submissionPromise, categoryPromise])
      .then(([userId, submissionTypes, categories]) => {
        this.setState({
          userId,
          submissionTypes,
          categories,
          submissionType: properties.defaultSubmissionType || submissionTypes[0] || 'Online',
          newCategory: categories[0] || 'Travel',
          loadingConfig: false
        });
      })
      .catch(err => {
        console.error("Metadata resolution failed:", err);
        this.setState({ loadingConfig: false });
      });
  }

  // Fetch claims from SharePoint list
  private _fetchSubmittedClaims(): void {
    const { siteUrl, spHttpClient, properties, userEmail } = this.props;

    if (!properties.parentListId) {
      return;
    }

    this.setState({ loadingClaims: true });

    // Build select query for mapped columns
    const selectFields = ['Id', 'Title', 'Created'];
    const {
      parentTitleColumn,
      parentClaimIdColumn,
      parentTotalAmountColumn,
      parentClaimStatusColumn,
      parentSubmissionDateColumn,
      parentEmployeeEmailColumn
    } = properties;

    if (parentTitleColumn && parentTitleColumn !== 'Title') selectFields.push(parentTitleColumn);
    if (parentClaimIdColumn) selectFields.push(parentClaimIdColumn);
    if (parentTotalAmountColumn) selectFields.push(parentTotalAmountColumn);
    if (parentClaimStatusColumn) selectFields.push(parentClaimStatusColumn);
    if (parentSubmissionDateColumn) selectFields.push(parentSubmissionDateColumn);
    if (parentEmployeeEmailColumn) selectFields.push(parentEmployeeEmailColumn);

    const selectQuery = `$select=${selectFields.join(',')}`;
    
    // Filter claims submitted by current user if employee email column is mapped
    let filterQuery = "";
    if (parentEmployeeEmailColumn) {
      filterQuery = `&$filter=${parentEmployeeEmailColumn} eq '${userEmail}'`;
    }

    const url = `${siteUrl}/_api/web/lists(guid'${properties.parentListId}')/items?${selectQuery}${filterQuery}&$orderby=Created desc&$top=50`;

    spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((res: SPHttpClientResponse) => res.json())
      .then((data: { value: any[] }) => {
        const claims = data.value.map(item => {
          const summary: IClaimSummary = {
            Id: item.Id,
            Title: item[parentTitleColumn || 'Title'] || item.Title,
            Created: item.Created
          };

          if (parentClaimIdColumn) summary.ClaimID = item[parentClaimIdColumn];
          if (parentTotalAmountColumn) summary.TotalAmount = item[parentTotalAmountColumn];
          if (parentClaimStatusColumn) {
            // Choice column value might be in object or string
            summary.ClaimStatus = typeof item[parentClaimStatusColumn] === 'object' && item[parentClaimStatusColumn]
              ? item[parentClaimStatusColumn].Value
              : item[parentClaimStatusColumn];
          }
          if (parentSubmissionDateColumn) summary.SubmissionDate = item[parentSubmissionDateColumn];

          return summary;
        });

        this.setState({ claims, loadingClaims: false });
      })
      .catch(err => {
        console.error("Error fetching submitted claims list:", err);
        this.setState({ loadingClaims: false });
      });
  }

  // Handle adding line item to details list in state
  private _handleAddLine = (e: React.FormEvent): void => {
    e.preventDefault();
    const { newTitle, newDate, newCategory, newDescription, newAmount, categories } = this.state;
    const { properties } = this.props;

    if (!newTitle.trim() || !newAmount || parseFloat(newAmount) <= 0) {
      alert("Please provide a valid Title and positive Amount for the expense item.");
      return;
    }

    const newLine: IDetailLine = {
      id: ++this._lineItemIdCounter,
      title: newTitle,
      date: properties.showChildExpenseDate !== false ? newDate : new Date().toISOString().split('T')[0],
      category: properties.showChildCategory !== false ? newCategory : (categories[0] || 'Travel'),
      description: properties.showChildDescription !== false ? newDescription : '',
      amount: parseFloat(newAmount)
    };

    this.setState(prevState => ({
      detailLines: [...prevState.detailLines, newLine],
      newTitle: '',
      newAmount: '',
      newDescription: ''
    }));
  };

  // Remove line item from state
  private _handleRemoveLine = (id: number): void => {
    this.setState(prevState => ({
      detailLines: prevState.detailLines.filter(line => line.id !== id)
    }));
  };

  // Submit form data to SharePoint Lists
  private _handleSubmit = (): void => {
    const { claimTitle, submissionType, detailLines, userId, submissionTypes } = this.state;
    const { siteUrl, spHttpClient, properties, userEmail } = this.props;

    // Default title if title field is hidden
    const finalClaimTitle = properties.showParentTitle !== false && claimTitle.trim() 
      ? claimTitle 
      : `Expense Claim - ${new Date().toLocaleDateString()}`;

    if (detailLines.length === 0) {
      alert("Please add at least one itemized cost line.");
      return;
    }

    this.setState({ isSubmitting: true, submitError: null });

    const totalAmount = detailLines.reduce((sum, item) => sum + item.amount, 0);

    // Stage 1: Post to Parent List
    const parentUrl = `${siteUrl}/_api/web/lists(guid'${properties.parentListId}')/items`;
    const parentPayload: any = {};
    
    parentPayload[properties.parentTitleColumn || 'Title'] = finalClaimTitle;
    
    if (properties.parentSubmissionTypeColumn) {
      parentPayload[properties.parentSubmissionTypeColumn] = properties.showParentSubmissionType !== false 
        ? submissionType 
        : (properties.defaultSubmissionType || submissionTypes[0] || 'Online');
    }
    if (properties.parentTotalAmountColumn) {
      parentPayload[properties.parentTotalAmountColumn] = totalAmount;
    }
    if (properties.parentEmployeeEmailColumn) {
      parentPayload[properties.parentEmployeeEmailColumn] = userEmail;
    }
    if (properties.parentSubmissionDateColumn) {
      parentPayload[properties.parentSubmissionDateColumn] = new Date().toISOString();
    }
    if (properties.parentEmployeeNameColumn && userId !== null) {
      parentPayload[`${properties.parentEmployeeNameColumn}Id`] = userId;
    }
    if (properties.parentClaimStatusColumn) {
      parentPayload[properties.parentClaimStatusColumn] = properties.defaultClaimStatus || 'Submitted';
    }

    const postHeaders = {
      'Accept': 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=nometadata',
      'odata-version': ''
    };

    spHttpClient.post(parentUrl, SPHttpClient.configurations.v1, {
      headers: postHeaders,
      body: JSON.stringify(parentPayload)
    })
      .then((res: SPHttpClientResponse) => {
        if (!res.ok) {
          return res.json().then(err => { throw err; });
        }
        return res.json();
      })
      .then((parentItem: { Id: number }) => {
        const parentId = parentItem.Id;

        // Stage 2: Post Batch/Multiple child entries to details list
        const childUrl = `${siteUrl}/_api/web/lists(guid'${properties.childListId}')/items`;
        const promises = detailLines.map(line => {
          const childPayload: any = {};
          
          childPayload[properties.childTitleColumn || 'Title'] = line.title;
          
          if (properties.childExpenseDateColumn) {
            childPayload[properties.childExpenseDateColumn] = new Date(line.date).toISOString();
          }
          if (properties.childCategoryColumn) {
            childPayload[properties.childCategoryColumn] = line.category;
          }
          if (properties.childAmountColumn) {
            childPayload[properties.childAmountColumn] = line.amount;
          }
          if (properties.childDescriptionColumn && line.description) {
            childPayload[properties.childDescriptionColumn] = line.description;
          }
          if (properties.childParentIdColumn) {
            // Write to Lookup Field using ID
            childPayload[`${properties.childParentIdColumn}Id`] = parentId;
          }

          return spHttpClient.post(childUrl, SPHttpClient.configurations.v1, {
            headers: postHeaders,
            body: JSON.stringify(childPayload)
          }).then((childRes: SPHttpClientResponse) => {
            if (!childRes.ok) {
              return childRes.json().then(err => { throw err; });
            }
            return childRes.json();
          });
        });

        return Promise.all(promises).then(() => parentId);
      })
      .then((parentId) => {
        this.setState({
          isSubmitting: false,
          submitSuccess: true,
          createdClaimID: `EXP-${new Date().getFullYear()}-${parentId}`,
          claimTitle: '',
          detailLines: []
        });
      })
      .catch(err => {
        console.error("Error submitting claim transaction:", err);
        const errMsg = err.error && err.error.message ? err.error.message.value : (err.message || "An unexpected error occurred during submission.");
        this.setState({
          isSubmitting: false,
          submitError: errMsg
        });
      });
  };

  private _closeSuccessScreen = (): void => {
    this.setState({
      submitSuccess: false,
      createdClaimID: null,
      submitError: null,
      currentView: 'dashboard'
    });
  };

  private _goToFormView = (): void => {
    this.setState({
      currentView: 'form',
      submitSuccess: false,
      submitError: null
    });
  };

  private _goToDashboardView = (): void => {
    this.setState({
      currentView: 'dashboard',
      submitSuccess: false,
      submitError: null
    });
  };

  public render(): React.ReactElement<ICustomExpenseClaimProps> {
    const { properties, userEmail, userName } = this.props;
    const {
      currentView,
      claims,
      loadingClaims,
      claimTitle,
      submissionType,
      detailLines,
      newTitle,
      newDate,
      newCategory,
      newDescription,
      newAmount,
      submissionTypes,
      categories,
      loadingConfig,
      isSubmitting,
      submitSuccess,
      submitError,
      createdClaimID
    } = this.state;

    // Guard: Webpart properties configuration check
    if (!properties.parentListId || !properties.childListId) {
      return (
        <div className={styles.container}>
          <div className={styles.configPlaceholder}>
            <div className={styles.placeholderIcon}>🛠️</div>
            <h2 className={styles.placeholderTitle}>Setup Required</h2>
            <p className={styles.placeholderText}>
              Please configure the Parent List and Child List column mappings inside the Web Part Property Pane to enable the transaction form.
            </p>
          </div>
        </div>
      );
    }

    if (loadingConfig) {
      return (
        <div className={styles.container}>
          <div className={styles.loadingWrapper}>
            <div className={styles.spinner}></div>
            <p>Fetching list schemas and user parameters...</p>
          </div>
        </div>
      );
    }

    // SUCCESS SUBMISSION SCREEN
    if (submitSuccess) {
      return (
        <div className={styles.container}>
          <div className={styles.successWrapper}>
            <div className={styles.successIcon}>✓</div>
            <h2 className={styles.successTitle}>Claim Submitted!</h2>
            <p className={styles.successText}>
              Your claim was successfully registered in the system.
            </p>
            <div className={styles.receiptCard}>
              <div className={styles.receiptRow}>
                <span className={styles.receiptLabel}>Assigned ID:</span>
                <span className={styles.receiptValue}>{createdClaimID || "Generating..."}</span>
              </div>
              <div className={styles.receiptRow}>
                <span className={styles.receiptLabel}>Status:</span>
                <span className={`${styles.receiptValue} ${styles.statusBadge}`}>Submitted</span>
              </div>
              <p className={styles.noticeText}>
                Power Automate has been triggered to generate the statement document and request manager approval.
              </p>
            </div>
            <button className={styles.primaryButton} onClick={this._closeSuccessScreen}>
              Back to Dashboard
            </button>
          </div>
        </div>
      );
    }

    // DASHBOARD VIEW
    if (currentView === 'dashboard') {
      return (
        <div className={styles.container}>
          <div className={styles.formHeader}>
            <div className={styles.headerFlex}>
              <div>
                <h1 className={styles.formTitle}>Custom Expense Claim Portal</h1>
                <p className={styles.formSubtitle}>View your claim status log or submit a new claim</p>
              </div>
              <button className={styles.newClaimBtn} onClick={this._goToFormView}>
                + Submit New Claim
              </button>
            </div>
          </div>

          <div className={styles.card}>
            <h2 className={styles.cardTitle}>My Submitted Claims Log</h2>
            
            {loadingClaims ? (
              <div className={styles.loadingWrapper}>
                <div className={styles.spinner}></div>
                <p>Loading your submitted claims...</p>
              </div>
            ) : claims.length === 0 ? (
              <div className={styles.emptyDashboard}>
                <div className={styles.emptyIcon}>📋</div>
                <h3>No claims submitted yet</h3>
                <p>Get started by clicking the "Submit New Claim" button above.</p>
              </div>
            ) : (
              <div className={styles.tableWrapper}>
                <table className={styles.table}>
                  <thead>
                    <tr>
                      <th>Submission Date</th>
                      <th>Claim ID</th>
                      <th>Claim Title</th>
                      <th style={{ textAlign: 'right' }}>Total Amount</th>
                      <th style={{ textAlign: 'center' }}>Workflow Status</th>
                    </tr>
                  </thead>
                  <tbody>
                    {claims.map(claim => {
                      const displayDate = claim.SubmissionDate 
                        ? new Date(claim.SubmissionDate).toLocaleDateString()
                        : (claim.Created ? new Date(claim.Created).toLocaleDateString() : '—');
                      const status = claim.ClaimStatus || 'Submitted';
                      
                      let statusClass = styles.badgeSubmitted;
                      if (status === 'Approved') statusClass = styles.badgeApproved;
                      else if (status === 'Rejected') statusClass = styles.badgeRejected;
                      else if (status === 'Pending Approval') statusClass = styles.badgePending;
                      else if (status === 'Completed') statusClass = styles.badgeCompleted;

                      return (
                        <tr key={claim.Id}>
                          <td>{displayDate}</td>
                          <td style={{ fontWeight: 600, color: '#1f4e78' }}>
                            {claim.ClaimID || "Generating ID..."}
                          </td>
                          <td style={{ fontWeight: 600 }}>{claim.Title}</td>
                          <td style={{ textAlign: 'right', fontWeight: 700 }}>
                            {claim.TotalAmount !== undefined ? `$${claim.TotalAmount.toFixed(2)}` : '—'}
                          </td>
                          <td style={{ textAlign: 'center' }}>
                            <span className={`${styles.statusBadge} ${statusClass}`}>
                              {status}
                            </span>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>
      );
    }

    // FORM VIEW
    const totalClaimAmount = detailLines.reduce((sum, item) => sum + item.amount, 0);

    return (
      <div className={styles.container}>
        <div className={styles.formHeader}>
          <div className={styles.headerFlex}>
            <div>
              <h1 className={styles.formTitle}>New Expense Claim Ingestion</h1>
              <p className={styles.formSubtitle}>Create a parent claim and append itemized expenditures in one step</p>
            </div>
            <button className={styles.backBtn} onClick={this._goToDashboardView} disabled={isSubmitting}>
              ← Back to Dashboard
            </button>
          </div>
        </div>

        {submitError && (
          <div className={styles.errorBanner}>
            <strong>Submission Error:</strong> {submitError}
          </div>
        )}

        <div className={styles.formLayout}>
          {/* Section 1: Parent Claim details */}
          <div className={styles.card}>
            <h2 className={styles.cardTitle}>1. General Claim Details</h2>
            
            {properties.parentEmployeeNameColumn && (
              <div className={styles.inputGroup}>
                <label className={styles.label}>Employee Name</label>
                <input
                  type="text"
                  className={styles.inputText}
                  value={userName}
                  disabled={true}
                />
              </div>
            )}

            {properties.parentEmployeeEmailColumn && (
              <div className={styles.inputGroup}>
                <label className={styles.label}>Employee Email</label>
                <input
                  type="text"
                  className={styles.inputText}
                  value={userEmail}
                  disabled={true}
                />
              </div>
            )}

            {properties.showParentTitle !== false && (
              <div className={styles.inputGroup}>
                <label className={styles.label}>Claim Title *</label>
                <input
                  type="text"
                  className={styles.inputText}
                  placeholder="e.g., Q2 Client Account Executive Dinner"
                  value={claimTitle}
                  onChange={e => this.setState({ claimTitle: e.target.value })}
                  disabled={isSubmitting}
                />
              </div>
            )}

            {properties.showParentSubmissionType !== false && (
              <div className={styles.inputGroup}>
                <label className={styles.label}>Submission Routing Type *</label>
                <select
                  className={styles.inputSelect}
                  value={submissionType}
                  onChange={e => this.setState({ submissionType: e.target.value })}
                  disabled={isSubmitting}
                >
                  {submissionTypes.map(t => (
                    <option key={t} value={t}>{t}</option>
                  ))}
                </select>
              </div>
            )}

            {properties.showParentTitle === false && properties.showParentSubmissionType === false && (
              <p className={styles.noticeText} style={{ textAlign: 'left', fontStyle: 'normal' }}>
                💡 General claim parameters are auto-configured (Claim Title defaults to current date). Focus on cost lines below.
              </p>
            )}
          </div>

          {/* Section 2: Inline grid inputs */}
          <div className={styles.card}>
            <h2 className={styles.cardTitle}>2. Itemized Expenditure Cost Lines</h2>
            
            <form onSubmit={this._handleAddLine} className={styles.gridForm}>
              <div className={styles.gridInputs} style={{ 
                gridTemplateColumns: `2fr ${properties.showChildExpenseDate !== false ? '1.2fr' : ''} ${properties.showChildCategory !== false ? '1.2fr' : ''} 1fr`.replace(/\s+/g, ' ').trim() 
              }}>
                <div className={styles.inputCol}>
                  <label className={styles.label}>Item Title *</label>
                  <input
                    type="text"
                    className={styles.inputText}
                    placeholder="e.g. Taxi Ride"
                    value={newTitle}
                    onChange={e => this.setState({ newTitle: e.target.value })}
                    disabled={isSubmitting}
                  />
                </div>
                
                {properties.showChildExpenseDate !== false && (
                  <div className={styles.inputCol}>
                    <label className={styles.label}>Expense Date *</label>
                    <input
                      type="date"
                      className={styles.inputDate}
                      value={newDate}
                      onChange={e => this.setState({ newDate: e.target.value })}
                      disabled={isSubmitting}
                    />
                  </div>
                )}
                
                {properties.showChildCategory !== false && (
                  <div className={styles.inputCol}>
                    <label className={styles.label}>Category *</label>
                    <select
                      className={styles.inputSelect}
                      value={newCategory}
                      onChange={e => this.setState({ newCategory: e.target.value })}
                      disabled={isSubmitting}
                    >
                      {categories.map(c => (
                        <option key={c} value={c}>{c}</option>
                      ))}
                    </select>
                  </div>
                )}
                
                <div className={styles.inputCol}>
                  <label className={styles.label}>Amount ($) *</label>
                  <input
                    type="number"
                    step="0.01"
                    className={styles.inputText}
                    placeholder="0.00"
                    value={newAmount}
                    onChange={e => this.setState({ newAmount: e.target.value })}
                    disabled={isSubmitting}
                  />
                </div>
              </div>
              
              <div className={styles.inputRow}>
                {properties.showChildDescription !== false ? (
                  <div className={styles.descCol}>
                    <label className={styles.label}>Description Details</label>
                    <textarea
                      className={styles.inputTextArea}
                      placeholder="Enter business context for this expense..."
                      value={newDescription}
                      onChange={e => this.setState({ newDescription: e.target.value })}
                      rows={2}
                      disabled={isSubmitting}
                    />
                  </div>
                ) : <div style={{ flex: 1 }}></div>}
                
                <div className={styles.buttonCol}>
                  <button type="submit" className={styles.secondaryButton} disabled={isSubmitting}>
                    + Add Line
                  </button>
                </div>
              </div>
            </form>

            {/* List Table */}
            <div className={styles.tableWrapper}>
              <table className={styles.table}>
                <thead>
                  <tr>
                    {properties.showChildExpenseDate !== false && <th>Date</th>}
                    <th>Item Title</th>
                    {properties.showChildCategory !== false && <th>Category</th>}
                    {properties.showChildDescription !== false && <th>Description</th>}
                    <th style={{ textAlign: 'right' }}>Amount</th>
                    <th style={{ width: '50px' }}></th>
                  </tr>
                </thead>
                <tbody>
                  {detailLines.length === 0 ? (
                    <tr>
                      <td colSpan={6} className={styles.emptyRow}>
                        No expenditures added yet. Use the fields above to add line items.
                      </td>
                    </tr>
                  ) : (
                    detailLines.map(line => (
                      <tr key={line.id}>
                        {properties.showChildExpenseDate !== false && <td>{line.date}</td>}
                        <td style={{ fontWeight: 600 }}>{line.title}</td>
                        {properties.showChildCategory !== false && (
                          <td>
                            <span className={styles.pillBadge}>{line.category}</span>
                          </td>
                        )}
                        {properties.showChildDescription !== false && (
                          <td className={styles.descCell}>{line.description || "—"}</td>
                        )}
                        <td style={{ textAlign: 'right', fontWeight: 600 }}>
                          ${line.amount.toFixed(2)}
                        </td>
                        <td style={{ textAlign: 'center' }}>
                          <button
                            type="button"
                            className={styles.trashBtn}
                            onClick={() => this._handleRemoveLine(line.id)}
                            disabled={isSubmitting}
                          >
                            🗑️
                          </button>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>

            {/* Summary Box */}
            <div className={styles.summaryContainer}>
              <div className={styles.summaryValueWrapper}>
                <span className={styles.summaryLabel}>Cumulative Claim Total:</span>
                <span className={styles.summaryValue}>${totalClaimAmount.toFixed(2)}</span>
              </div>
              <button
                className={styles.primaryButton}
                onClick={this._handleSubmit}
                disabled={isSubmitting || (properties.showParentTitle !== false && !claimTitle.trim()) || detailLines.length === 0}
              >
                {isSubmitting ? (
                  <div className={styles.btnSpinnerWrapper}>
                    <div className={styles.btnSpinner}></div>
                    <span>Submitting Claim...</span>
                  </div>
                ) : (
                  "Submit Form and Receipts"
                )}
              </button>
            </div>
          </div>
        </div>
      </div>
    );
  }
}
