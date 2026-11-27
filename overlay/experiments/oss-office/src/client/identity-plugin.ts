import { Injector, Plugin, setDependencies, UserManagerService } from '@univerjs/core';
import type { WorkspaceUser } from './workspace-api.js';

/** Public plugin DI supplies the account identity used by the community comment editor. */
export class OfficeIdentityPlugin extends Plugin {
  static override pluginName = 'OFFICE_SESSION_IDENTITY';
  constructor(private readonly config: { user: WorkspaceUser }, protected override readonly _injector: Injector,
    private readonly users: UserManagerService) { super(); }
  override onStarting() {
    this.users.setCurrentUser({ userID: this.config.user.id, name: this.config.user.displayName,
      ...(this.config.user.avatarUrl ? { avatar: this.config.user.avatarUrl } : {}) });
  }
}
setDependencies(OfficeIdentityPlugin, [Injector, UserManagerService], 1);
