import { Presence } from '@grapecity-software/js-collaboration-presence-client';
import { bindPresence } from '@grapecity-software/spread-sheets-collaboration-client';

const colors = { user1: '#7658ee', user2: '#0d9b88', user3: '#e79926' };

export async function connectPresence(workbook, connection, key, role, permission) {
    const presence = new Presence(connection);
    const host = document.getElementById(`${key}-presence`);
    const user = { id: role, name: role, color: colors[role], permission };
    const render = () => {
        const users = new Map();
        if (connection.connected) users.set(user.id, user);
        for (const state of Object.values(presence.otherStates)) {
            if (state.user) users.set(state.user.id, state.user);
        }
        host.replaceChildren();
        for (const person of users.values()) {
            const avatar = document.createElement('span');
            avatar.className = 'presence-avatar';
            avatar.style.backgroundColor = colors[person.id] || '#64748b';
            avatar.textContent = person.name.replace('user', 'U');
            avatar.title = `${person.name}${person.id === role ? '（我）' : ''} · 在线`;
            host.appendChild(avatar);
        }
        const label = document.createElement('span');
        label.className = 'presence-count';
        label.textContent = connection.connected ? `${users.size} 人在线` : '已断开';
        host.appendChild(label);
        host.dataset.online = String(connection.connected);
    };
    await bindPresence(workbook, presence, user, { onPresencesUpdate: render });
    connection.on('disconnect', () => {
        host.replaceChildren();
        host.textContent = '离线 · 等待重连';
        host.dataset.online = 'false';
    });
    connection.on('connect', render);
    connection.on('reconnect', render);
    render();
    return presence;
}
