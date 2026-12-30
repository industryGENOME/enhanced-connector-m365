import { takesOnly } from '../microsoft/input.js';
import type { ReadTool } from '../tools.js';
import { saysState, saysWithdrawn, type Requests } from './requests.js';

/**
 * cec_approval_status. It tells what became of a request on the approval page, or withdraws one that waits. It
 * can never approve, send or lengthen one. It changes nothing at Microsoft, so it works on a read-only account.
 */
export const approvalStatusTool = (requests: Requests): ReadTool => ({
  kind: 'read',
  name: 'cec_approval_status',
  title: 'Approval: outcome or withdraw',
  description:
    "Tells what became of a request for approval on the connector's page. It can also withdraw one that still waits, and it can never approve or send one. When the person says in the chat not to send, or wants it changed, withdraw the request first. After a call that broke off, ask for the outcome before trying again. It is for requests on the page alone: a card in the chat tells its own outcome.",
  input: {
    request: { type: 'string', description: 'The ID after "Request:" in the answer that gave the link. It is not in the link.' },
    withdraw: { type: 'boolean', enum: [true], description: 'True to withdraw it. Leave it out to ask for the outcome.' },
  },
  required: ['request'],
  // It asks nothing of Microsoft, and an account for files alone has requests too: those of the file tools.
  isFileTool: true,
  // It changes nothing outside the connector, but a request that was withdrawn is gone.
  labels: { readOnlyHint: false, destructiveHint: false, openWorldHint: false },

  problemWith({ withdraw, ...others }) {
    if (Object.keys(others).some((name) => name !== 'request')) return takesOnly(['alias', 'request', 'withdraw'], true);
    return withdraw === undefined || withdraw === true ? undefined : '"withdraw" must be true, or left out.';
  },

  read: (account, { request: id, withdraw }, personId) => {
    const request = requests.byId(personId, account, id);
    // The same words whatever the reason.
    if (!request) {
      return Promise.resolve({
        refused: `This request is not known for "${account.alias}". It is older than an hour, from before a restart of the connector, or was never made. Look whether it was done, such as in Sent Items, Drafts or the calendar, before you ask the person again.`,
      });
    }
    const from = `From: ${request.sender}\n`;
    const withdrawn = saysWithdrawn(request);
    if (withdraw === true && requests.leave(request, 'withdrawn', { text: withdrawn })) {
      return Promise.resolve({ itemIds: [], text: from + withdrawn, isWithdrawal: true });
    }
    const late = withdraw === true ? 'This was not withdrawn, because it does not wait any more. ' : '';
    // Whatever came from Microsoft is wrapped in it already.
    return Promise.resolve({ itemIds: [], text: from + late + saysState(request) });
  },
});
