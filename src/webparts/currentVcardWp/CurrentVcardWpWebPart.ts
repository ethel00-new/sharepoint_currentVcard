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
      <div style="padding: 32px 20px; font-family: 'Segoe UI', system-ui, sans-serif; max-width: 960px; margin: 0 auto;">
        
        <div style="display: flex; flex-wrap: wrap; gap: 40px; justify-content: center; align-items: flex-start;">

          <!-- Name Card -->
          <div style="flex: 1; min-width: 380px;">
            <div style="
              background: white;
              border-radius: 24px;
              box-shadow: 0 15px 40px rgba(0, 0, 0, 0.10),
                        0 2px 10px rgba(0, 0, 0, 0.06);
              overflow: hidden;
              border: 1px solid #f0f0f0;
            ">

              <!-- Accent Bar -->
              <div style="height: 10px; background: linear-gradient(90deg, #0078d4, #106ebe, #3b99f4);"></div>
              
              <div style="padding: 40px 36px 36px;">
                
                <!-- Avatar + Name -->
                <div style="display: flex; align-items: center; gap: 28px; margin-bottom: 36px;">
                  <div style="
                    width: 108px;
                    height: 108px;
                    background: linear-gradient(135deg, #0078d4, #005a9e);
                    color: white;
                    font-size: 42px;
                    font-weight: 700;
                    display: flex;
                    align-items: center;
                    justify-content: center;
                    border-radius: 50%;
                    flex-shrink: 0;
                    box-shadow: 0 10px 30px rgba(0, 120, 212, 0.4);
                    border: 6px solid white;
                  ">
                    ${initials}
                  </div>
                  
                  <div>
                    <h2 style="margin: 0 0 10px 0; font-size: 28px; font-weight: 600; color: #1f2937;">
                      ${user.displayName ?? 'N/A'}
                    </h2>
                    <p style="margin: 0; color: #475569; font-size: 17px; font-weight: 500;">
                      ${user.jobTitle ?? 'No title available'}
                    </p>
                  </div>
                </div>

                <!-- Contact Info -->
                <div style="display: flex; flex-direction: column; gap: 24px; font-size: 15.8px;">
                  
                  <div style="display: flex; align-items: center; gap: 18px;">
                    <div style="width: 28px; color: #64748b; font-size: 23px; text-align: center;">✉️</div>
                    <div>
                      <div style="font-size: 13px; color: #64748b; letter-spacing: 0.5px; margin-bottom: 2px;">EMAIL</div>
                      <a href="mailto:${user.mail || user.userPrincipalName}" 
                         style="color: #0f172a; font-weight: 500; text-decoration: none;">
                        ${user.mail || user.userPrincipalName || 'N/A'}
                      </a>
                    </div>
                  </div>

                  <div style="display: flex; align-items: center; gap: 18px;">
                    <div style="width: 28px; color: #64748b; font-size: 23px; text-align: center;">📱</div>
                    <div>
                      <div style="font-size: 13px; color: #64748b; letter-spacing: 0.5px; margin-bottom: 2px;">MOBILE</div>
                      <div style="font-weight: 500; color: #0f172a;">
                        ${user.mobilePhone || user.businessPhones?.[0] || 'N/A'}
                      </div>
                    </div>
                  </div>

                  ${user.officeLocation ? `
                  <div style="display: flex; align-items: center; gap: 18px;">
                    <div style="width: 28px; color: #64748b; font-size: 23px; text-align: center;">🏢</div>
                    <div>
                      <div style="font-size: 13px; color: #64748b; letter-spacing: 0.5px; margin-bottom: 2px;">OFFICE</div>
                      <div style="font-weight: 500; color: #0f172a;">
                        ${user.officeLocation}
                      </div>
                    </div>
                  </div>` : ''}

                </div>
              </div>
            </div>
          </div>

          <!-- QR Code Section -->
          <div style="flex: 1; min-width: 300px; display: flex; flex-direction: column; align-items: center; justify-content: center; text-align: center;">
            
            <div style="margin-bottom: 28px;">
              <div style="font-size: 17px; font-weight: 600; color: #1e2937; margin-bottom: 6px;">
                Scan to save contact
              </div>
              <div style="font-size: 14px; color: #64748b;">
                Point your phone camera at the QR code
              </div>
            </div>

            ${qrDataUrl ? `
              <div style="
                background: white; 
                padding: 24px; 
                border-radius: 24px; 
                box-shadow: 0 15px 45px rgba(0,0,0,0.12);
                border: 1px solid #f1f5f9;
              ">
                <img src="${qrDataUrl}" 
                     alt="vCard QR Code" 
                     style="width: 260px; height: 260px; border-radius: 12px;">
              </div>
            ` : `
              <div style="color: #dc2626; padding: 60px 40px; background: #fef2f2; border-radius: 16px;">
                Failed to generate QR code
              </div>
            `}

          </div>

        </div>

        ${this.properties.description ? `
        <div style="text-align: center; margin-top: 40px; color: #64748b; font-size: 14px;">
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
        width: 280,
        margin: 2,
        color: { 
          dark: '#0f172a', 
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