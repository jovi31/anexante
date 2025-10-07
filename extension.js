const vscode = require('vscode');

const winax = require('winax');


/**
 * @param {vscode.ExtensionContext} context
 */
function activate(context) {
	const disposable = vscode.commands.registerCommand('anexante.sendMail', function (uri) {
		if (!uri) {
			vscode.window.showErrorMessage("Please select a file first.");
			return;
		}

		vscode.window.showInformationMessage(`Sending file: ${uri.fsPath}`);

		try {
			const outlook = new winax.Object("Outlook.Application");
			const mail = outlook.CreateItem(0); // 0 = MailItem

			mail.Attachments.Add(uri.fsPath);

			mail.Display();
		} catch (err) {
			vscode.window.showErrorMessage("Failed to create Outlook mail item. Make sure Outlook is installed and configured properly. Error: " + err.message);
		}
	});

	context.subscriptions.push(disposable);
}

function deactivate() {}

module.exports = {
	activate,
	deactivate
}
