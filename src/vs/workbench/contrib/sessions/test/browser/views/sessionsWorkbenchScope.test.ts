/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { Emitter } from '../../../../../../base/common/event.js';
import { extUriBiasedIgnorePathCase } from '../../../../../../base/common/resources.js';
import { URI } from '../../../../../../base/common/uri.js';
import { upcastPartial } from '../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { ConfigurationTarget } from '../../../../../../platform/configuration/common/configuration.js';
import { TestConfigurationService } from '../../../../../../platform/configuration/test/common/testConfigurationService.js';
import { NullLogService } from '../../../../../../platform/log/common/log.js';
import { InMemoryStorageService } from '../../../../../../platform/storage/common/storage.js';
import { IUriIdentityService } from '../../../../../../platform/uriIdentity/common/uriIdentity.js';
import { IWorkspaceContextService, WorkbenchMode } from '../../../../../../platform/workspace/common/workspace.js';
import { IEditableWorkspaceContextService } from '../../../../../services/configuration/common/configuration.js';
import { getInboxWorkspaceFilter, getInboxWorkspaceOptions, SessionsListFilters } from '../../../browser/views/sessionsListFilters.js';
import { AgenticModeSessionsScopeContribution, SessionsWorkbenchScopeService } from '../../../browser/views/sessionsWorkbenchScope.js';
import { IAgenticModeService } from '../../../../../services/agenticMode/common/agenticMode.js';
import { SESSIONS_LIST_WORKSPACES_FILTER_SETTING } from '../../../common/sessionConfig.js';
import { buildTestSession } from '../../common/testSessionBuilder.js';

suite('SessionsWorkbenchScopeService', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	/** An Agents window with the setting `enabled`, recording each scope it is set to. */
	function createService(enabled: boolean, windowFolders: URI[] = []) {
		const scopes: (string | undefined)[] = [];
		const onDidChangeWorkbenchMode = store.add(new Emitter<WorkbenchMode>());
		const workspace = upcastPartial<IWorkspaceContextService & Pick<IEditableWorkspaceContextService, 'setWorkbenchScope'>>({
			onDidChangeWorkbenchMode: onDidChangeWorkbenchMode.event,
			getWorkbenchMode: () => WorkbenchMode.Agents,
			setWorkbenchScope: (value: URI | undefined) => { scopes.push(value?.path); },
		});
		const configurationService = new TestConfigurationService({ [SESSIONS_LIST_WORKSPACES_FILTER_SETTING]: enabled });
		store.add(configurationService.onDidChangeConfigurationEmitter);
		const setEnabled = async (value: boolean) => {
			await configurationService.setUserConfiguration(SESSIONS_LIST_WORKSPACES_FILTER_SETTING, value);
			configurationService.onDidChangeConfigurationEmitter.fire({
				affectsConfiguration: section => section === SESSIONS_LIST_WORKSPACES_FILTER_SETTING,
				affectedKeys: new Set([SESSIONS_LIST_WORKSPACES_FILTER_SETTING]),
				change: { keys: [SESSIONS_LIST_WORKSPACES_FILTER_SETTING], overrides: [] },
				source: ConfigurationTarget.USER,
			});
		};
		return { service: new SessionsWorkbenchScopeService(workspace, configurationService, upcastPartial<IAgenticModeService>({ windowFolders })), scopes, setEnabled };
	}

	/** The filters of a list, on storage of its own so that its pick is its own. */
	function createFilters(workspace?: string | 'none'): SessionsListFilters {
		const filters = store.add(new SessionsListFilters(store.add(new InMemoryStorageService()), new NullLogService(), new TestConfigurationService(), upcastPartial<IUriIdentityService>({ extUri: extUriBiasedIgnorePathCase })));
		if (workspace) {
			filters.setInboxWorkspace(workspace === 'none' ? 'none' : getInboxWorkspaceFilter(buildTestSession({ id: workspace, title: workspace, workspace }).session));
		}
		return filters;
	}

	test('scopes the window to the bar registered or changed last, falls back to the remaining bar, and to no workspace once none is left', () => {
		const { service, scopes } = createService(true);
		const first = createFilters('first');
		const second = createFilters('second');

		const firstBar = service.registerScopeBar(first);
		const secondBar = service.registerScopeBar(second);
		first.setInboxWorkspace('none');
		first.setInboxWorkspace(getInboxWorkspaceFilter(buildTestSession({ id: 'first', title: 'first', workspace: 'first' }).session));
		firstBar.dispose();
		secondBar.dispose();
		service.dispose();

		assert.deepStrictEqual(scopes.map(scope => scope?.split('/').at(-1)), [
			// The first bar, the second registered later, No Workspace picked in the first, its workspace again,
			// the remaining second bar once the first closes, no workspace once no bar is left; not again on dispose
			'first', 'second', undefined, 'first', 'second', undefined,
		]);
	});

	test('scopes the window only while its setting is on, and back to no workspace as it turns off or the service is disposed', async () => {
		const { service, scopes, setEnabled } = createService(false);
		const bar = service.registerScopeBar(createFilters('app'));
		const neverOn = [...scopes];
		await setEnabled(true);
		await setEnabled(false);
		await setEnabled(true);
		service.dispose();
		bar.dispose();

		assert.deepStrictEqual({ neverOn, scopes: scopes.map(scope => scope?.split('/').at(-1)) }, {
			neverOn: [],
			// On, off, on again, disposed while on
			scopes: ['app', undefined, 'app', undefined],
		});
	});

	test('offers the window\'s own folders in the scope bar only while it scopes the window, also before they have sessions', async () => {
		const { service, setEnabled } = createService(false, [URI.file('/home/user/projects/repo'), URI.file('/home/user/projects/APP')]);
		const filters = createFilters();
		const sessionOptions = getInboxWorkspaceOptions(['app', 'other'].map(workspace => buildTestSession({ id: workspace, title: workspace, workspace }).session));
		const offered = (environment?: string) => filters.withWindowWorkspaces(sessionOptions, service.windowWorkspaces.get(), environment).map(workspace => workspace.label);
		const off = offered();
		await setEnabled(true);
		const on = offered();
		const otherEnvironment = offered('remote');
		service.dispose();

		assert.deepStrictEqual({ off, on, otherEnvironment }, {
			off: ['app', 'other'],
			// `…/APP` is the `app` sessions' folder where paths ignore case, so it is not offered twice
			on: ['app', 'other', 'repo'],
			otherEnvironment: ['app', 'other'],
		});
	});

	test('starts a window entering Agentic Mode on its first folder, or on all sessions without folders, only with the setting on', () => {
		const run = (enabled: boolean, windowFolders: URI[], stored?: string) => {
			const onDidChange = store.add(new Emitter<boolean>());
			const storageService = store.add(new InMemoryStorageService());
			const logService = new NullLogService();
			if (stored) {
				SessionsListFilters.storeInboxWorkspace(storageService, logService, getInboxWorkspaceFilter(buildTestSession({ id: stored, title: stored, workspace: stored }).session));
			}
			const agenticModeService = upcastPartial<IAgenticModeService>({ onDidChange: onDidChange.event, windowFolders });
			store.add(new AgenticModeSessionsScopeContribution(agenticModeService, new TestConfigurationService({ [SESSIONS_LIST_WORKSPACES_FILTER_SETTING]: enabled }), storageService, logService));
			const picks = () => {
				const filters = new SessionsListFilters(storageService, logService, new TestConfigurationService(), upcastPartial<IUriIdentityService>({ extUri: extUriBiasedIgnorePathCase }));
				const workspace = filters.inboxScope.workspace;
				filters.dispose();
				return workspace === undefined ? 'all' : workspace === 'none' ? 'none' : workspace.label;
			};
			onDidChange.fire(true);
			const entered = picks();
			onDidChange.fire(false);
			return { entered, left: picks() };
		};
		const folder = (name: string) => URI.file(`/work/${name}`);

		assert.deepStrictEqual({
			folder: run(true, [folder('repo')], 'other'),
			multiRoot: run(true, [folder('first'), folder('second')]),
			empty: run(true, [], 'other'),
			settingOff: run(false, [folder('repo')], 'other'),
		}, {
			// Leaving keeps the pick, as a pick of the user's would be
			folder: { entered: 'repo', left: 'repo' },
			multiRoot: { entered: 'first', left: 'first' },
			empty: { entered: 'all', left: 'all' },
			settingOff: { entered: 'other', left: 'other' },
		});
	});
});
