/**
 * Comment threads, read through Drive: a spreadsheet's comments are a Drive
 * resource, so this works on uploaded .xlsx files as well as native Sheets.
 */

import { z } from 'zod';
import { withGoogleAuth as requirePermissionSecure } from '../auth.js';
import { wrapHandler, toolResponse } from '../lib/errors.js';
import { makeDriveRequest } from '../lib/google.js';

/** Comments per page, Drive's maximum. */
const COMMENTS_PAGE_SIZE = 100;

const COMMENT_FIELDS = 'nextPageToken,comments(id,content,author(displayName),createdTime,modifiedTime,resolved,anchor,quotedFileContent(value),replies(id,content,author(displayName),createdTime))';

interface DriveComment {
  id: string;
  content?: string;
  author?: { displayName?: string };
  createdTime?: string;
  modifiedTime?: string;
  resolved?: boolean;
  anchor?: string;
  quotedFileContent?: { value?: string };
  replies?: DriveComment[];
}

function commentOutput(c: DriveComment) {
  return {
    id: c.id,
    content: c.content ?? '',
    ...(c.author?.displayName !== undefined && { author: c.author.displayName }),
    ...(c.createdTime !== undefined && { createdTime: c.createdTime }),
    ...(c.modifiedTime !== undefined && { modifiedTime: c.modifiedTime }),
  };
}

export const commentTools = {
      list_comments: {
        description: 'List the comment threads on a spreadsheet, newest first, with replies, resolution state and the cell they are anchored to. Anchors come back as Google\'s raw anchor string. Works on uploaded .xlsx files too. Returns up to 100 threads per call; pass nextPageToken back as page_token for more.',
        readOnlyHint: true,
        outputSchema: {
          id: z.string(),
          comments: z.array(z.object({
            id: z.string(),
            content: z.string(),
            author: z.string().optional(),
            createdTime: z.string().optional(),
            modifiedTime: z.string().optional(),
            resolved: z.boolean().optional().describe('Present when the thread has been resolved'),
            anchor: z.string().optional().describe('Raw Drive anchor; for Sheets a JSON string naming the tab and range'),
            quoted: z.string().optional().describe('The cell text the comment was left on'),
            replies: z.array(z.object({
              id: z.string(),
              content: z.string(),
              author: z.string().optional(),
              createdTime: z.string().optional(),
            })).optional(),
          })),
          nextPageToken: z.string().nullable(),
        },
        schema: {
          spreadsheet_id: z.string().describe('Google Sheets spreadsheet ID'),
          page_token: z.string().optional().describe('Token from a previous call for the next page'),
        },
        handler: requirePermissionSecure("https://www.googleapis.com/auth/drive.readonly", wrapHandler(async ({ spreadsheet_id, page_token }: any, context: any) => {
          const { accessToken } = context;
          const params = new URLSearchParams({
            pageSize: String(COMMENTS_PAGE_SIZE),
            fields: COMMENT_FIELDS,
            ...(page_token && { pageToken: page_token }),
          });
          const result = await makeDriveRequest(
            `/files/${encodeURIComponent(spreadsheet_id)}/comments?${params}`,
            accessToken,
          ) as { comments?: DriveComment[]; nextPageToken?: string };

          const comments = (result.comments ?? []).map((c) => ({
            ...commentOutput(c),
            ...(c.resolved !== undefined && { resolved: c.resolved }),
            ...(c.anchor !== undefined && { anchor: c.anchor }),
            ...(c.quotedFileContent?.value !== undefined && { quoted: c.quotedFileContent.value }),
            ...(c.replies?.length && { replies: c.replies.map(commentOutput) }),
          }));

          return toolResponse({
            id: spreadsheet_id,
            comments,
            nextPageToken: result.nextPageToken || null,
          });
        })),
      },
};
