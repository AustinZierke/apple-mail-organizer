/**
 * JavaScript for Automation (JXA) bridge for Apple Mail.
 * Invoked by mail_organizer.py via: osascript -l JavaScript mail_bridge.js <op> '<json>'
 *
 * Compatible with Apple Mail 16.x on macOS Ventura through macOS Tahoe (26.x).
 */

function run(argv) {
    if (!argv || argv.length < 1) {
        throw new Error('Usage: mail_bridge.js <operation> [json_payload]');
    }

    const op = argv[0];
    const payload = argv.length > 1 ? JSON.parse(argv[1]) : {};

    switch (op) {
        case 'mail_version':
            return mailVersion();
        case 'list_accounts':
            return listAccounts();
        case 'ensure_folders':
            return ensureFolders(payload);
        case 'fetch_messages':
            return fetchMessages(payload);
        case 'apply_actions':
            return applyActions(payload);
        default:
            throw new Error('Unknown operation: ' + op);
    }
}

function mailVersion() {
    const Mail = Application('Mail');
    return JSON.stringify({
        mail_version: Mail.version(),
        bridge_version: '1.0.0'
    });
}

function listAccounts() {
    const Mail = Application('Mail');
    const accounts = Mail.accounts();
    const names = [];
    for (let i = 0; i < accounts.length; i++) {
        names.push(accounts[i].name());
    }
    return JSON.stringify(names);
}

function ensureFolders(payload) {
    const Mail = Application('Mail');
    const accountNames = payload.accounts || [];
    const folderNames = payload.folders || [];
    const created = [];
    const existing = [];

    const accounts = resolveAccounts(Mail, accountNames);

    accounts.forEach(function (acct) {
        folderNames.forEach(function (folderName) {
            const mb = findMailbox(acct, folderName);
            if (mb) {
                existing.push({account: acct.name(), folder: folderName});
            } else {
                const newMb = Mail.Mailbox({name: folderName});
                acct.mailboxes.push(newMb);
                created.push({account: acct.name(), folder: folderName});
            }
        });
    });

    return JSON.stringify({created: created, existing: existing});
}

function fetchMessages(payload) {
    const Mail = Application('Mail');
    const accountNames = payload.accounts || [];
    const mailboxName = payload.mailbox || 'INBOX';
    const includeSource = !!payload.include_source;
    const limit = payload.limit || 0;

    const accounts = resolveAccounts(Mail, accountNames);
    const messages = [];

    accounts.forEach(function (acct) {
        const mb = findMailbox(acct, mailboxName);
        if (!mb) {
            return;
        }

        const msgs = mb.messages();
        const total = msgs.length;
        const max = limit > 0 ? Math.min(limit, total) : total;

        for (let i = 0; i < max; i++) {
            const m = msgs[i];
            const entry = {
                account: acct.name(),
                mailbox: mailboxName,
                id: m.id(),
                subject: m.subject() || '',
                sender: m.sender() || '',
                message_id: normalizeMessageId(m.messageId()),
                date_received: m.dateReceived() ? m.dateReceived().toISOString() : '',
                read: m.readStatus(),
                flagged: m.flaggedStatus()
            };

            if (includeSource) {
                try {
                    entry.source = m.source();
                } catch (e) {
                    entry.source = '';
                }
            }

            messages.push(entry);
        }
    });

    return JSON.stringify(messages);
}

function applyActions(payload) {
    const Mail = Application('Mail');
    const actions = payload.actions || [];
    const dryRun = !!payload.dry_run;
    const results = {
        applied: 0,
        skipped: 0,
        errors: []
    };

    actions.forEach(function (action) {
        try {
            const result = applyOneAction(Mail, action, dryRun);
            if (result === 'applied') {
                results.applied += 1;
            } else {
                results.skipped += 1;
            }
        } catch (e) {
            results.errors.push({
                action: action,
                error: String(e)
            });
        }
    });

    return JSON.stringify(results);
}

function applyOneAction(Mail, action, dryRun) {
    const acct = Mail.accounts.byName(action.account);
    const msg = findMessage(acct, action.mailbox, action.id);
    if (!msg) {
        throw new Error('Message not found: ' + action.account + '/' + action.mailbox + '#' + action.id);
    }

    if (dryRun) {
        return 'applied';
    }

    switch (action.type) {
        case 'move':
            msg.move({to: resolveDestinationMailbox(acct, action.folder)});
            break;
        case 'flag':
            msg.flaggedStatus = true;
            break;
        case 'unflag':
            msg.flaggedStatus = false;
            break;
        case 'mark_read':
            msg.readStatus = true;
            break;
        case 'mark_unread':
            msg.readStatus = false;
            break;
        case 'delete':
            msg.delete();
            break;
        case 'archive':
            msg.move({to: resolveArchiveMailbox(acct)});
            break;
        default:
            throw new Error('Unknown action type: ' + action.type);
    }

    return 'applied';
}

function resolveAccounts(Mail, accountNames) {
    const all = Mail.accounts();
    if (!accountNames || accountNames.length === 0) {
        const out = [];
        for (let i = 0; i < all.length; i++) {
            out.push(all[i]);
        }
        return out;
    }

    const selected = [];
    accountNames.forEach(function (name) {
        selected.push(Mail.accounts.byName(name));
    });
    return selected;
}

function findMailbox(account, name) {
    const mailboxes = account.mailboxes();
    for (let i = 0; i < mailboxes.length; i++) {
        if (mailboxes[i].name() === name) {
            return mailboxes[i];
        }
    }
    return null;
}

function findMessage(account, mailboxName, messageId) {
    const mb = findMailbox(account, mailboxName);
    if (!mb) {
        return null;
    }

    const msgs = mb.messages.whose({id: messageId});
    if (msgs.length > 0) {
        return msgs[0];
    }

    // Fallback scan if whose-filter misses (seen on some Mail versions).
    const all = mb.messages();
    for (let i = 0; i < all.length; i++) {
        if (all[i].id() === messageId) {
            return all[i];
        }
    }
    return null;
}

function resolveDestinationMailbox(account, folderName) {
    const mb = findMailbox(account, folderName);
    if (!mb) {
        throw new Error('Mailbox not found: ' + folderName + ' on ' + account.name());
    }
    return mb;
}

function resolveArchiveMailbox(account) {
    const candidates = ['Archive', 'Archived', 'All Mail'];
    for (let i = 0; i < candidates.length; i++) {
        const mb = findMailbox(account, candidates[i]);
        if (mb) {
            return mb;
        }
    }
    throw new Error('No archive mailbox found for account: ' + account.name());
}

function normalizeMessageId(raw) {
    if (!raw) {
        return '';
    }
    return String(raw).trim().toLowerCase();
}