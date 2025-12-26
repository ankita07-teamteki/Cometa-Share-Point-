import { Component, Inject, ChangeDetectionStrategy, HostListener, OnInit, ChangeDetectorRef } from '@angular/core';
import {
  UntypedFormGroup,
  UntypedFormBuilder,
  ReactiveFormsModule,
} from '@angular/forms';
import { ApiService } from '@services/api.service';
import {
  MatLegacyDialogRef as MatDialogRef,
  MAT_LEGACY_DIALOG_DATA as MAT_DIALOG_DATA,
  MatLegacyDialogModule,
} from '@angular/material/legacy-dialog';
import { MatLegacySnackBar as MatSnackBar } from '@angular/material/legacy-snack-bar';
import { SelectSnapshot, ViewSelectSnapshot } from '@ngxs-labs/select-snapshot';
import { DepartmentsState } from '@store/departments.state';
import { Store } from '@ngxs/store';
import { UserState } from '@store/user.state';
import { Departments } from '@store/actions/departments.actions';
import { BehaviorSubject } from 'rxjs';
import {
  MatLegacyCheckboxChange as MatCheckboxChange,
  MatLegacyCheckboxModule,
} from '@angular/material/legacy-checkbox';
import { AsyncPipe } from '@angular/common';
import { TranslateModule } from '@ngx-translate/core';
import { MatLegacyButtonModule } from '@angular/material/legacy-button';
import { LetDirective } from '../../directives/ng-let.directive';
import { MatLegacyTooltipModule } from '@angular/material/legacy-tooltip';
import { DisableAutocompleteDirective } from '../../directives/disable-autocomplete.directive';
import { MatLegacyInputModule } from '@angular/material/legacy-input';
import { MatLegacyFormFieldModule } from '@angular/material/legacy-form-field';
import { InputFocusService } from '../../services/inputFocus.service';
import { KEY_CODES } from '@others/enums';

@Component({
  selector: 'modify-department',
  templateUrl: './modify-department.component.html',
  styleUrls: ['./modify-department.component.scss'],
  changeDetection: ChangeDetectionStrategy.OnPush,
  standalone: true,
  imports: [
    MatLegacyDialogModule,
    ReactiveFormsModule,
    MatLegacyFormFieldModule,
    MatLegacyInputModule,
    DisableAutocompleteDirective,
    MatLegacyCheckboxModule,
    MatLegacyTooltipModule,
    LetDirective,
    MatLegacyButtonModule,
    TranslateModule,
    AsyncPipe,
  ],
})
export class ModifyDepartmentComponent implements OnInit {
  rForm: UntypedFormGroup;
  timeoutForm: UntypedFormGroup;
  loading: boolean = false;

  expireDaysChecked$ = new BehaviorSubject<boolean>(false);
  isSharepointEnabled: boolean = false;

  @SelectSnapshot(DepartmentsState) departments: Department[];
  @ViewSelectSnapshot(UserState) account: UserInfo;

  /** Current selected department */
  department: Department;

  constructor(
    private dialogRef: MatDialogRef<ModifyDepartmentComponent>,
    @Inject(MAT_DIALOG_DATA) private department_id: number,
    private _api: ApiService,
    private fb: UntypedFormBuilder,
    private snack: MatSnackBar,
    private _store: Store,
    private inputFocusService: InputFocusService,
    private cdRef: ChangeDetectorRef
  ) {
    this.department = this.departments.find(
      dept => dept.department_id === this.department_id
    );

    if (!this.department.settings.sharepoint_settings) {
      this.department.settings.sharepoint_settings = {
        tenant_id: '',
        client_id: '',
        client_secret: '',
        site_name: '',
        share_point_hostname: '',
      };
    }

    const expireDays = this.department.settings?.result_expire_days
      ? parseInt(this.department.settings.result_expire_days, 10)
      : 90;

    this.rForm = this.fb.group({
      department_name: [this.department.department_name],
      continue_on_failure: [
        {
          value: this.department.settings.continue_on_failure,
          disabled: this.account?.settings?.continue_on_failure === false,
        },
      ],
      step_timeout: [this.department.settings?.step_timeout || 60],
      result_expire_days: [expireDays],
      queue_name: [this.department.settings?.queue_name || ''],
      telegram_chat_ids: [this.department.settings?.telegram_chat_ids || ''],
      validate_duplicate_feature_names: [
        this.department.settings?.validate_duplicate_feature_names === true,
      ],

      sharepoint_settings: this.fb.group({
        tenant_id: [this.department.settings?.sharepoint_settings?.tenant_id],
        client_id: [this.department.settings?.sharepoint_settings?.client_id],
        client_secret: [this.department.settings?.sharepoint_settings?.client_secret],
        site_name: [this.department.settings?.sharepoint_settings?.site_name],
        share_point_hostname: [this.department.settings?.sharepoint_settings?.share_point_hostname],
        // result_expire_days: [this.department.settings?.sharepoint_settings?.result_expire_days || null],
      }),
    });

    this.timeoutForm = this.fb.group({
      step_timeout_from: [''],
      step_timeout_to: [''],
    });

    this.expireDaysChecked$.next(!!this.department.settings.result_expire_days);

  }

  ngOnInit(): void {
    // Show SharePoint fields unconditionally in this dialog.
    // The global configuration `COMETA_FEATURE_SHAREPOINT_ENABLED` is intentionally ignored here.
    console.log('Department id:', this.department_id);
    console.log('Department object:', this.department);
    this.isSharepointEnabled = true;

    // Trigger change detection since using OnPush strategy
    try {
      this.cdRef.detectChanges();
    } catch (e) {
      console.error('Change detection error:', e);
    }
  }

  handleExpires = ({ checked }: MatCheckboxChange) => {
    this.expireDaysChecked$.next(checked);
  };

  // Update sharepoint nested form group without adding validators (simple field behavior)
  onSharepointFieldChange(field: string, value: string) {
    const grp = this.rForm.get('sharepoint_settings');
    if (grp) {
      grp.patchValue({ [field]: value });
    }
  }

  modifyDepartment(values) {
    const sp = values.sharepoint_settings || {};
    
    // Validate SharePoint fields: if any field is entered, all 5 must be filled
    const fieldNames = {
      tenant_id: 'Tenant ID',
      client_id: 'Client ID',
      client_secret: 'Client Secret',
      site_name: 'Site Name',
      share_point_hostname: 'SharePoint Hostname'
    };

    // Check if at least one field has a value
    const hasAnyField = !!(
      sp.tenant_id?.toString().trim() ||
      sp.client_id?.toString().trim() ||
      sp.client_secret?.toString().trim() ||
      sp.site_name?.toString().trim() ||
      sp.share_point_hostname?.toString().trim()
    );

    // If at least one field is entered, validate that all 5 fields are filled
    if (hasAnyField) {
      const missingFields: string[] = [];
      
      // Check each field
      if (!sp.tenant_id?.toString().trim()) {
        missingFields.push(fieldNames.tenant_id);
      }
      if (!sp.client_id?.toString().trim()) {
        missingFields.push(fieldNames.client_id);
      }
      if (!sp.client_secret?.toString().trim()) {
        missingFields.push(fieldNames.client_secret);
      }
      if (!sp.site_name?.toString().trim()) {
        missingFields.push(fieldNames.site_name);
      }
      if (!sp.share_point_hostname?.toString().trim()) {
        missingFields.push(fieldNames.share_point_hostname);
      }

      // If any field is missing, show error message and return
      if (missingFields.length > 0) {
        const fieldList = missingFields.join(', ');
        const message = missingFields.length === 1
          ? `Please enter ${fieldList} field.`
          : `Please enter the following fields: ${fieldList}.`;
        
        this.snack.open(message, 'OK', {
          duration: 5000,
          panelClass: ['cometa-snackbar']
        });
        return;
      }
    }

    const isSharepointComplete =
      !!sp.tenant_id?.toString().trim() &&
      !!sp.client_id?.toString().trim() &&
      !!sp.client_secret?.toString().trim() &&
      !!sp.site_name?.toString().trim() &&
      !!sp.share_point_hostname?.toString().trim();

    const payload = {
      department_name: values.department_name,
      settings: {
        //...this.department.settings,
        continue_on_failure: values.continue_on_failure,
        step_timeout: values.step_timeout,
        result_expire_days: this.expireDaysChecked$.getValue()
          ? values.result_expire_days
          : null,
        queue_name: values.queue_name,
        telegram_chat_ids: values.telegram_chat_ids,
        validate_duplicate_feature_names: values.validate_duplicate_feature_names,
        sharepoint_settings: { ...values.sharepoint_settings, enabled: isSharepointComplete },
      },
    };

    console.log('Modify Department payload:', payload);

    this._api.modifyDepartment(this.department_id, payload).subscribe(
      res => {
        if (res.success) {
          // Update COMETA_FEATURE_SHAREPOINT_ENABLED based on completeness of SharePoint fields
          this.updateSharepointFeatureFlag(isSharepointComplete);
          this._store.dispatch(
            new Departments.UpdateDepartment(this.department_id, payload)
          );

          // Reset the form AFTER successful submission
          this.rForm.reset({
            department_name: '',
            continue_on_failure: false,
            step_timeout: 60,
            result_expire_days: null,
            queue_name: '',
            telegram_chat_ids: '',
            validate_duplicate_feature_names: false,
            sharepoint_settings: {
              tenant_id: '',
              client_id: '',
              client_secret: '',
              site_name: '',
              share_point_hostname: '',
            }
          });
          this.expireDaysChecked$.next(false); // also reset checkbox state
          //this.dialogRef.close();
          this.snack.open('Department modified successfully!', 'OK');
           this.dialogRef.close();
        } else {
          this.snack.open('An error ocurred', 'OK');
        }
      },
      () => this.snack.open('An error ocurred', 'OK')
    );
  }

  private updateSharepointFeatureFlag(isEnabled: boolean) {
    this._api.getCometaConfigurations().subscribe({
      next: (configs: Configuration[]) => {
        const existing = configs.find(
          (c: Configuration) =>
            c.configuration_name === 'COMETA_FEATURE_SHAREPOINT_ENABLED'
        );
        const value = isEnabled ? 'True' : 'False';
        if (existing) {
          this._api
            .patchConfigurations({
              ...existing,
              configuration_value: value,
            } as Configuration)
            .subscribe({
              next: () => {
                console.log(
                  'COMETA_FEATURE_SHAREPOINT_ENABLED updated to',
                  value
                );
              },
              error: err =>
                console.error('Failed to update configuration:', err),
            });
        } else {
          this._api
            .setConfigurations({
              id: 0 as any, // backend will assign
              configuration_name: 'COMETA_FEATURE_SHAREPOINT_ENABLED',
              configuration_value: value,
              default_value: 'False',
              encrypted: false,
              created_by: '',
              updated_by: '',
              created_on: '',
              updated_on: '',
              can_be_deleted: true,
              can_be_edited: true,
            } as unknown as Configuration)
            .subscribe({
              next: () => {
                console.log(
                  'COMETA_FEATURE_SHAREPOINT_ENABLED created with',
                  value
                );
              },
              error: err =>
                console.error('Failed to create configuration:', err),
            });
        }
      },
      error: err =>
        console.error('Failed to fetch configurations:', err),
    });
  }

  // Check if focused on input or textarea
  onInputFocus() {
    this.inputFocusService.setInputFocus(true);
  }

  onInputBlur() {
    this.inputFocusService.setInputFocus(false);
  }

  @HostListener('document:keydown', ['$event'])
  handleKeyDown(event: KeyboardEvent) {
    if (event.keyCode === KEY_CODES.ENTER && event.ctrlKey) {
      event.preventDefault();
      if (!this.loading) {
        // Call the modifyDepartment function with the form values
        this.modifyDepartment(this.rForm.value);
      }
    }
  }
}


