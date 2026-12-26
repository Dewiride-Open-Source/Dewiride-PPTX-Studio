/** What a ground-truth fixture says of the questions it answers. */

/**
 * A question put to PowerPoint: how many of its probes the rule fits, as `fitted/asked`, and how many
 * each other reading does.
 */
export interface Finding {
  readonly question: string;
  readonly fits: string;
  readonly rivals: Readonly<Record<string, string>>;
}

const fitsAll = (score: string): boolean => {
  const [fitted, asked] = score.split('/').map(Number);
  return fitted === asked;
};

/** How many questions and rivals there are, and which scores leave a question open. */
export function tallyOf(findings: readonly Finding[]): {
  readonly questions: number;
  readonly rivals: number;
  readonly open: readonly string[];
} {
  const rivals = findings.flatMap(({ question, rivals: scores }) =>
    Object.entries(scores).map(([rival, score]) => [`${question}: ${rival}`, score] as const),
  );
  const open = [
    ...findings.filter(({ fits }) => !fitsAll(fits)).map(({ question }) => question),
    ...rivals.filter(([, score]) => fitsAll(score)).map(([rival]) => rival),
  ];
  return { questions: findings.length, rivals: rivals.length, open };
}
