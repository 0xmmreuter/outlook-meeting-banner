import { shell } from "electron";
import {
  InteractionRequiredAuthError,
  type AccountInfo,
  type AuthenticationResult,
  PublicClientApplication,
  type Configuration,
} from "@azure/msal-node";
import {
  DataProtectionScope,
  PersistenceCachePlugin,
  PersistenceCreator,
} from "@azure/msal-node-extensions";
import { dirname, join } from "node:path";
import { mkdirSync } from "node:fs";
import { homedir } from "node:os";
import type { MicrosoftConfig } from "./config";

export const GRAPH_SCOPES = ["User.Read", "Calendars.ReadBasic"];

export class NotSignedInError extends Error {
  constructor() {
    super("Sign in to Microsoft 365 before checking the calendar.");
    this.name = "NotSignedInError";
  }
}

export class MicrosoftAuthService {
  private pca: PublicClientApplication | null = null;
  private account: AccountInfo | null = null;

  constructor(private readonly config: MicrosoftConfig | null) {}

  get isConfigured(): boolean {
    return Boolean(this.config);
  }

  async initialize(): Promise<void> {
    if (!this.config) {
      return;
    }

    const cachePath = join(
      homedir(),
      ".config",
      "outlook-meeting-banner",
      "msal-cache.json",
    );
    mkdirSync(dirname(cachePath), { recursive: true });

    const persistence = await PersistenceCreator.createPersistence({
      cachePath,
      dataProtectionScope: DataProtectionScope.CurrentUser,
      serviceName: "outlook-meeting-banner",
      accountName: "msal-cache",
      usePlaintextFileOnLinux: false,
    });

    const msalConfig: Configuration = {
      auth: {
        clientId: this.config.clientId,
        authority: this.config.authority,
      },
      cache: {
        cachePlugin: new PersistenceCachePlugin(persistence),
      },
    };

    this.pca = new PublicClientApplication(msalConfig);
    this.account = await this.findCachedAccount();
  }

  async getAccount(): Promise<AccountInfo | null> {
    if (!this.pca) {
      return null;
    }

    if (!this.account) {
      this.account = await this.findCachedAccount();
    }

    return this.account;
  }

  async signIn(): Promise<AccountInfo> {
    const pca = this.requireClient();
    const result = await pca.acquireTokenInteractive({
      scopes: GRAPH_SCOPES,
      openBrowser: async (url) => {
        await shell.openExternal(url);
      },
      successTemplate:
        "<html><body><h1>Signed in</h1><p>You can close this tab and return to Outlook Meeting Banner.</p></body></html>",
      errorTemplate:
        "<html><body><h1>Sign in failed</h1><p>Return to the app and try again.</p></body></html>",
    });

    const authenticationResult = this.requireAuthenticationResult(result);
    this.account = authenticationResult.account;
    return authenticationResult.account;
  }

  async signOut(): Promise<void> {
    const pca = this.requireClient();
    const account = await this.getAccount();

    if (account) {
      await pca.getTokenCache().removeAccount(account);
    }

    this.account = null;
  }

  async getAccessToken(interactive = false): Promise<string> {
    const pca = this.requireClient();
    const account = await this.getAccount();

    if (!account) {
      if (!interactive) {
        throw new NotSignedInError();
      }

      const signedInAccount = await this.signIn();
      const interactiveResult = await pca.acquireTokenSilent({
        account: signedInAccount,
        scopes: GRAPH_SCOPES,
      });
      return this.requireAuthenticationResult(interactiveResult).accessToken;
    }

    try {
      const result = await pca.acquireTokenSilent({
        account,
        scopes: GRAPH_SCOPES,
      });

      return this.requireAuthenticationResult(result).accessToken;
    } catch (error) {
      if (interactive && error instanceof InteractionRequiredAuthError) {
        const result = await pca.acquireTokenInteractive({
          scopes: GRAPH_SCOPES,
          openBrowser: async (url) => {
            await shell.openExternal(url);
          },
        });

        this.account = this.requireAuthenticationResult(result).account;
        return this.requireAuthenticationResult(result).accessToken;
      }

      throw error;
    }
  }

  private requireClient(): PublicClientApplication {
    if (!this.pca) {
      throw new Error(
        "Microsoft auth is not configured. Add MS_CLIENT_ID and MS_TENANT_ID to .env.",
      );
    }

    return this.pca;
  }

  private requireAuthenticationResult(
    result: AuthenticationResult | null,
  ): AuthenticationResult & { account: AccountInfo; accessToken: string } {
    const account = result?.account;
    const accessToken = result?.accessToken;

    if (!result || !account || !accessToken) {
      throw new Error("Microsoft sign-in did not return an account and access token.");
    }

    return {
      ...result,
      account,
      accessToken,
    };
  }

  private async findCachedAccount(): Promise<AccountInfo | null> {
    const pca = this.requireClient();
    const accounts = await pca.getTokenCache().getAllAccounts();
    return accounts[0] ?? null;
  }
}
