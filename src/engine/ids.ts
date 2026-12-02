let seq = 0;

export const newRuleId = (): string => `r${Date.now().toString(36)}${(seq++).toString(36)}`;
