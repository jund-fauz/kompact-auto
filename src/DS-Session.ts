export function me(): string { return Session.getActiveUser().getEmail() }
