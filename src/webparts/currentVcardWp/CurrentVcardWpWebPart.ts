import { Version } from '@microsoft/sp-core-library';
import {
  BaseClientSideWebPart,
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-webpart-base';

import { MSGraphClientV3 } from '@microsoft/sp-http';
import * as MicrosoftGraph from '@microsoft/microsoft-graph-types';

import QRCode from 'qrcode';

export interface ICurrentVcardWpWebPartProps {
  description: string;
}

export default class CurrentVcardWpWebPart extends BaseClientSideWebPart<ICurrentVcardWpWebPartProps> {

  private currentUser: MicrosoftGraph.User | null = null;

  public async render(): Promise<void> {
    if (!this.currentUser) {
      await this._getCurrentUser();
      return;
    }

    const user = this.currentUser;
    const initials = this._getInitials(user.displayName);
    const vCard = this._generateVCard(user);
    const qrDataUrl = await this._generateQRCode(vCard);

    this.domElement.innerHTML = `
      <div style="padding: 40px 20px; font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; max-width: 1000px; margin: 0 auto; background: #f9fafb;">
        
        <div style="display: flex; justify-content: center;">

          <!-- Enhanced Name Card -->
          <div style="width: 100%; max-width: 720px;">
            <div style="
              background: white;
              border-radius: 28px;
              box-shadow: 0 25px 60px rgba(0, 0, 0, 0.12),
                          0 4px 12px rgba(0, 0, 0, 0.06);
              overflow: hidden;
              border: 1px solid #e5e7eb;
            ">

              <!-- Top Accent -->
              <div style="height: 14px; background: linear-gradient(90deg, #0078d4, #2b88e0, #5ba4f0);"></div>
              
              <div style="padding: 48px 52px; display: flex; gap: 52px; align-items: flex-start;">

                <!-- Left: Avatar + Details -->
                <div style="flex: 1;">
                  <div style="display: flex; align-items: center; gap: 32px; margin-bottom: 38px;">
                    <div style="
                      width: 50px;
                      height: 50px;
                      background: linear-gradient(135deg, #0078d4, #005a9e);
                      color: white;
                      font-size: 20px;
                      font-weight: 700;
                      display: flex;
                      align-items: center;
                      justify-content: center;
                      border-radius: 50%;
                      flex-shrink: 0;
                      box-shadow: 0 5px 10px rgba(0, 120, 212, 0.38);
                      border: 7px solid #ffffff;
                      position: relative;
                    ">
                      ${initials}
                      <div style="position: absolute; inset: -4px; border-radius: 50%; border: 3px solid rgba(255,255,255,0.6);"></div>
                    </div>
                    
                    <div style="flex: 1;">
                      <h2 style="margin: 0 0 6px 0; font-size: 29px; font-weight: 600; color: #1f2937; line-height: 1.05;">
                        ${user.displayName ?? 'N/A'}
                      </h2>
                      <p style="margin: 0; color: #475569; font-size: 17.5px; font-weight: 500;">
                        ${user.jobTitle ?? 'No title available'}
                      </p>
                    </div>
                  </div>

                  <!-- Contact Info -->
                  <div style="display: flex; flex-direction: column; gap: 26px; font-size: 16px;">

                    <div style="display: flex; align-items: center; gap: 20px;">
                      <div style="width: 28px; font-size: 24px; color: #3b82f6; text-align: center;">✉️</div>
                      <div style="flex: 1;">
                        <div style="font-size: 12.8px; color: #64748b; font-weight: 500; letter-spacing: 0.6px;">EMAIL</div>
                        <a href="mailto:${user.mail || user.userPrincipalName}" 
                          style="color: #1e40af; font-weight: 500; text-decoration: none;">
                          ${user.mail || user.userPrincipalName || 'N/A'}
                        </a>
                      </div>
                    </div>

                    <div style="display: flex; align-items: center; gap: 20px;">
                      <div style="width: 28px; font-size: 24px; color: #3b82f6; text-align: center;">📱</div>
                      <div style="flex: 1;">
                        <div style="font-size: 12.8px; color: #64748b; font-weight: 500; letter-spacing: 0.6px;">MOBILE</div>
                        <div style="font-weight: 500; color: #1f2937;">
                          ${user.mobilePhone || user.businessPhones?.[0] || 'N/A'}
                        </div>
                      </div>
                    </div>

                    ${user.officeLocation ? `
                    <div style="display: flex; align-items: center; gap: 20px;">
                      <div style="width: 28px; font-size: 24px; color: #3b82f6; text-align: center;">🏢</div>
                      <div style="flex: 1;">
                        <div style="font-size: 12.8px; color: #64748b; font-weight: 500; letter-spacing: 0.6px;">OFFICE</div>
                        <div style="font-weight: 500; color: #1f2937;">
                          ${user.officeLocation}
                        </div>
                      </div>
                    </div>` : ''}

                  </div>
                </div>

                <!-- Right: QR Code -->
                <div style="flex: 0 0 245px; text-align: center; padding-left: 10px; border-left: 1px solid #e2e8f0;">

                  ${qrDataUrl ? `
                    <div style="
                      background: #f8fafc;
                      padding: 10px;
                      border-radius: 20px;
                      box-shadow: inset 0 2px 8px rgba(0,0,0,0.04);
                    ">
                      <img src="${qrDataUrl}" 
                          alt="vCard QR Code" 
                          style="width: 208px; height: 208px; border-radius: 12px; display: block; margin: 0 auto;">
                    </div>
                  ` : `
                    <div style="color: #dc2626; padding: 50px 20px; background: #fef2f2; border-radius: 16px;">
                      Failed to generate QR code
                    </div>
                  `}

                </div>

              </div>
            </div>
          </div>

        </div>

        ${this.properties.description ? `
        <div style="text-align: center; margin-top: 48px; color: #64748b; font-size: 14.5px;">
          ${this.properties.description}
        </div>` : ''}

      </div>
    `;
  }

  private _getInitials(displayName: string | null | undefined): string {
    if (!displayName) return '??';
    return displayName
      .trim()
      .split(/\s+/)
      .map(n => n[0] || '')
      .join('')
      .toUpperCase()
      .slice(0, 2);
  }

  private async _generateQRCode(vCard: string): Promise<string> {
    try {
      return await QRCode.toDataURL(vCard, {
        width: 300,        // Increased quality
        margin: 1,
        color: { 
          dark: '#111827', 
          light: '#ffffff' 
        }
      });
    } catch (err) {
      console.error('QR Code generation failed:', err);
      return '';
    }
  }

  private _generateVCard(user: MicrosoftGraph.User): string {
    const displayName = user.displayName ?? '';
    const nameParts = displayName.trim().split(/\s+/);
    const lastName = nameParts.pop() || '';
    const firstName = nameParts.join(' ');

    const mobile = user.mobilePhone || user.businessPhones?.[0] || '';
    const email = user.mail || user.userPrincipalName || '';
    const jobTitle = user.jobTitle ?? '';
    const office = user.officeLocation ?? '';

    return `BEGIN:VCARD
VERSION:3.0
N:${lastName};${firstName};;;
FN:${displayName}
ORG:Microsoft
TITLE:${jobTitle}
TEL;TYPE=CELL,VOICE:${mobile}
EMAIL;TYPE=WORK,INTERNET:${email}
${office ? `ADR;TYPE=WORK:;;${office};;;` : ''}
END:VCARD`.replace(/\n/g, '\r\n');
  }

  private async _getCurrentUser(): Promise<void> {
    try {
      const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');

      const user: MicrosoftGraph.User = await client
        .api('/me')
        .version('v1.0')
        .select('displayName,userPrincipalName,mail,mobilePhone,jobTitle,businessPhones,officeLocation')
        .get();

      this.currentUser = user;
      await this.render();

    } catch (error) {
      console.error('Error fetching current user:', error);
      this.domElement.innerHTML = `
        <div style="padding: 40px; text-align: center; color: #d13438;">
          <strong>Unable to load your information</strong><br><br>
          Please make sure the web part has <strong>User.Read</strong> permission.
        </div>`;
    }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: "Settings" },
          groups: [
            {
              groupName: "Basic",
              groupFields: [
                PropertyPaneTextField('description', { 
                  label: 'Description (optional)' 
                })
              ]
            }
          ]
        }
      ]
    };
  }
}