var CHARS = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";

function makeRef() {
  var ref = "";
  do {
    ref = "";
    for (var i = 0; i < 8; i++) {
      ref += CHARS.charAt(Math.floor(Math.random() * CHARS.length));
    }
  } while (!/[A-Z]/.test(ref) || !/[0-9]/.test(ref));
  return ref;
}

function fail(event) {
  event.completed({ allowEvent: false, errorMessage: "Reference number add nahi ho saka. Dobara Send karein." });
}

function onMessageSendHandler(event) {
  var item = Office.context.mailbox.item;
  item.subject.getAsync(function (result) {
    if (result.status !== Office.AsyncResultStatus.Succeeded) { return fail(event); }
    var subject = result.value || "";
    if (subject.toUpperCase().indexOf("[REF-") !== -1) {
      return event.completed({ allowEvent: true });
    }
    var tag = " [REF-" + makeRef() + "]";
    item.subject.setAsync(subject.slice(0, 255 - tag.length) + tag, function (set) {
      if (set.status !== Office.AsyncResultStatus.Succeeded) { return fail(event); }
      event.completed({ allowEvent: true });
    });
  });
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
