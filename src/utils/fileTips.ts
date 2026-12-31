import { endingOf, type Finding } from './fileTrouble';
import { t } from './i18n';

export interface Tip {
  title: string;
  steps: string[];
}

/** What the tips pop-up says: what is wrong, what to try, the best first, and one fact worth knowing. */
export interface Advice {
  what: string;
  tips: Tip[];
  know: string;
}

const APPS = {
  Word: { protect: () => t('Protect Document'), newType: () => t('Word Document (*.docx)') },
  Excel: { protect: () => t('Protect Workbook'), newType: () => t('Excel Workbook (*.xlsx)') },
  PowerPoint: { protect: () => t('Protect Presentation'), newType: () => t('PowerPoint Presentation (*.pptx)') },
};

const appFor = (kind: string): keyof typeof APPS => (/^x/.test(kind) ? 'Excel' : /^p/.test(kind) ? 'PowerPoint' : 'Word');

const freshCopy = (): Tip => ({
  title: t('Get a fresh copy'),
  steps: [
    t('Download the file again and wait until it finishes, or ask the sender to send it again.'),
    t('Then choose the new file here.'),
  ],
});

const olderCopy = (): Tip => ({
  title: t('Go back to an older copy'),
  steps: [
    t('Right-click the folder that holds the file and choose **Restore previous versions**.'),
    t('Open an older version and copy your file out of it.'),
    t('Is the list empty? Then Windows was not set to keep older copies.'),
  ],
});

/** The advice for one file. Steps in Windows show only there. */
export function adviceFor({ file, problem, kind }: Finding, userAgent = navigator.userAgent): Advice {
  const windows = /Windows NT/.test(userAgent);
  const phone = /Android|iPhone|iPad|Mobile/.test(userAgent);
  const onWindows = (...tips: Tip[]) => (windows ? tips : []);
  const app = appFor(kind);
  const ending = `.${endingOf(file.name)}`;

  switch (problem) {
    case 'damaged-office':
      return {
        what: t('Part of this file is missing or damaged, so it cannot be opened here.'),
        tips: [
          ...onWindows({
            title: t('Let {app} repair it', { app }),
            steps: [
              t('Open **{app}**, then choose **File**, **Open**, **Browse**.', { app }),
              t('Click your file **once**. Do not double-click it.'),
              t('Click the **small arrow** next to **Open**, then **Open and Repair**.'),
              t('Save the file, then choose it here again.'),
            ],
          }),
          freshCopy(),
          ...onWindows(olderCopy()),
        ],
        know: t('A file can get damaged when a download stops early, or when a USB stick is pulled out too soon.'),
      };
    case 'damaged':
      return {
        what: t('Part of this file is missing or damaged, so it cannot be opened here.'),
        tips: [freshCopy(), ...onWindows(olderCopy())],
        know: t('A file can get damaged when a download stops early, or when a USB stick is pulled out too soon.'),
      };
    case 'locked-office':
      return {
        what: t('This file is locked with a password. Only someone who knows the password can unlock it.'),
        tips: [
          ...onWindows({
            title: t('Take the password off in {app}', { app }),
            steps: [
              t('Open the file in **{app}** and type the password.', { app }),
              t('Choose **File**, **Info**, **{protect}**, **Encrypt with Password**.', { protect: APPS[app].protect() }),
              t('Empty the box and press **OK**.'),
              t('Save it under a new name, then choose it here.'),
            ],
          }),
          {
            title: t('I do not know the password'),
            steps: [
              t('Ask the person who made the file for the password, or for a copy without one.'),
              t('Is it your own file? Look for an older copy that has no password yet.'),
            ],
          },
        ],
        know: t('Keep the locked copy too. The unlocked one can be read by anyone who gets it.'),
      };
    case 'locked-pdf':
      return {
        what: t('This PDF is locked with a password, or it does not allow changes.'),
        tips: [
          ...(phone
            ? []
            : [
                {
                  title: t('Make an unlocked copy'),
                  steps: [
                    t('Open the PDF in **Chrome** or **Edge**. Type the password if it asks for one.'),
                    t('Press the **printer button** at the top.'),
                    t('As the printer, choose **Save as PDF**, then press **Save**.'),
                    t('Choose the new file here.'),
                  ],
                },
              ]),
          {
            title: t('It does not open, or it cannot be printed'),
            steps: [t('Ask the person who made the PDF for the password, or for a copy that is not locked.')],
          },
        ],
        know: t('A PDF can have two locks: one for opening it, and one that only stops changes, copying or printing. With the second kind, the new copy may hold its pages as pictures.'),
      };
    case 'empty':
      return {
        what: t('There is nothing in this file. Its size is 0.'),
        tips: [
          {
            title: t('Copy or download it again'),
            steps: [
              t('Go back to where the file came from, and copy or download it again.'),
              t('Wait until it finishes completely.'),
              t('Then choose the new file here.'),
            ],
          },
          ...onWindows(olderCopy()),
        ],
        know: t('Eject a USB stick before you pull it out. Otherwise the last files on it may be empty.'),
      };
    case 'web-page':
      return {
        what: t('The name of this file ends in {ending}, but inside it is a web page. The download did not work.', { ending }),
        tips: [
          {
            title: t('Download it again'),
            steps: [
              t('Go back to the website and **sign in** again.'),
              t('Press the download button once more.'),
              t('Wait until it finishes, then choose the new file here.'),
            ],
          },
        ],
        know: t('This can happen when a website has signed you out and sends its sign-in page instead of your file.'),
      };
    case 'scan':
      return {
        what: t('This PDF is a photo of paper, so there are no letters to copy.'),
        tips: [
          ...onWindows({
            title: t('Let Windows read the text'),
            steps: [
              t('Open the PDF so that the page fills your screen.'),
              t('Press **Windows + Shift + S** and draw a box around the text.'),
              t('Click the picture that pops up, then **Text actions**.'),
              t('Choose **Copy all text** and paste it into Word.'),
            ],
          }),
          {
            title: t('Save the pages as pictures instead'),
            steps: [
              t('Close this window and look for **Convert To** on the page.'),
              t('Choose **PNG** or **JPG**, then convert again.'),
            ],
          },
        ],
        know: windows
          ? t('The reading happens on your own computer. Nothing is sent anywhere.')
          : t('In a scan, a computer sees only dots of colour, not letters.'),
      };
    case 'old-office':
      return {
        what: t('This is an older {app} file ({ending}) that this app cannot open. It is not damaged.', { app, ending }),
        tips: [
          {
            title: t('Save it as a new {app} file', { app }),
            steps: [
              t('Open the file in **{app}**.', { app }),
              t('Choose **File**, then **Save As**.'),
              t('Under the file name, choose **{type}**, then press **Save**.', { type: APPS[app].newType() }),
              t('Choose the new file here.'),
            ],
          },
        ],
        know: t('Word, Excel and PowerPoint got new file types in 2007. The new endings have an x: .docx, .xlsx and .pptx.'),
      };
    case 'wrong-ending':
      return {
        what: t('The name of this file ends in {ending}, but inside it is a .{kind} file.', { ending, kind }),
        tips: [
          {
            title: t('Correct the ending of the name'),
            steps: [
              ...(windows ? [t('In the folder, choose **View**, **Show**, **File name extensions**.')] : []),
              ...(windows ? [t('Right-click the file and choose **Rename**.')] : [t('Rename the file.')]),
              t('Change {ending} at the end to **.{kind}**.', { ending, kind }),
              t('Choose the file here again.'),
            ],
          },
        ],
        know: t('The ending only tells programs how to read a file. Changing it does not change what is inside.'),
      };
    case 'heic':
      return {
        what: t('This is an iPhone photo type (HEIC) that this app cannot open. It is not damaged.'),
        tips: [
          {
            title: t('Make the iPhone take JPG photos'),
            steps: [
              t('On the iPhone, open **Settings**, then **Camera**.'),
              t('Tap **Formats**, then **Most Compatible**.'),
              t('New photos will now open here.'),
            ],
          },
          {
            title: t('I need this old photo now'),
            steps: [
              t('On the iPhone, open the photo and send it to yourself by email.'),
              t('Save it from the email. It may arrive as a JPG photo, which opens here.'),
            ],
          },
        ],
        know: t('HEIC photos take up less room on the phone. JPG photos open almost everywhere.'),
      };
    case 'unreachable':
      return {
        what: t('The app can no longer read this file. It was moved, renamed or changed after you chose it, or it is only online.'),
        tips: [
          {
            title: t('Choose it again'),
            steps: [
              t('Check that the file is still in its folder. If it is on a USB stick, check that the stick is plugged in.'),
              t('Choose the file here again.'),
            ],
          },
          ...onWindows({
            title: t('Is it in OneDrive?'),
            steps: [
              t('Connect to the internet.'),
              t('Right-click the file and choose **Always keep on this device**.'),
              t('Wait for the green tick, then choose the file here again.'),
            ],
          }),
        ],
        know: t('The app reads a file right where it is, so leave it there until the work is done.'),
      };
    case 'memory':
      return {
        what: t('This job is too big for the free memory of this device.'),
        tips: [
          {
            title: t('Free some memory'),
            steps: [
              t('Close tabs and apps that you do not need, then try again.'),
              t('If that is not enough, restart the device and open only this app.'),
            ],
          },
          {
            title: t('Make the job smaller'),
            steps: [
              t('Use fewer files at a time.'),
              t('Cut a long PDF into parts with **Split** first.'),
            ],
          },
        ],
        know: t('Memory holds what is open right now. It is not the same as free space on the disk.'),
      };
  }
}
