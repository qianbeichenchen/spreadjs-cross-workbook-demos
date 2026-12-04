import { Presence } from '@grapecity-software/js-collaboration-presence-client';
import { bindPresence } from '@grapecity-software/spread-sheets-collaboration-client';

export async function connectPresence(workbook, connection, key, user, permission) {
    const presence = new Presence(connection);
    const host = document.getElementById(`${key}-presence`);
    const person = { id: user.id, name: user.name, color: user.color, permission };
    const render = () => {
        const people = new Map();
        if (connection.connected) people.set(person.id, person);
        for (const state of Object.values(presence.otherStates)) if (state.user) people.set(state.user.id, state.user);
        host.replaceChildren();
        for (const item of people.values()) {
            const avatar = document.createElement('span');
            avatar.className = 'presence-avatar'; avatar.style.backgroundColor = item.color || '#64748b';
            avatar.textContent = item.id.replace('user', 'U'); avatar.title = item.name;
            host.append(avatar);
        }
        const count = document.createElement('span'); count.className = 'presence-count';
        count.textContent = connection.connected ? `${people.size} 人在线` : '离线'; host.append(count);
    };
    await bindPresence(workbook, presence, person, { onPresencesUpdate: render });
    connection.on('disconnect', render); connection.on('reconnect', render); render();
    return presence;
}
