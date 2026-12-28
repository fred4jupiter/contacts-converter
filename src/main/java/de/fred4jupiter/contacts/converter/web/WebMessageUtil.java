package de.fred4jupiter.contacts.converter.web;

import org.springframework.context.MessageSource;
import org.springframework.context.i18n.LocaleContextHolder;
import org.springframework.stereotype.Component;
import org.springframework.web.servlet.mvc.support.RedirectAttributes;

/**
 * Helper class for preparing messages shown on top of the next page.
 */
@Component
public class WebMessageUtil {

    private static final String MSG_ATTRIBUTE_NAME = "globalMessage";

    private final MessageSource messageSource;

    public WebMessageUtil(MessageSource messageSource) {
        this.messageSource = messageSource;
    }

    public void addInfoMsg(RedirectAttributes redirect, String msgKey, Object... params) {
        addMessage(redirect, "alert-success", msgKey, params);
    }

    public void addErrorMsg(RedirectAttributes redirect, String msgKey, Object... params) {
        addMessage(redirect, "alert-danger", msgKey, params);
    }

    private void addMessage(RedirectAttributes redirect, String cssClass, String msgKey, Object... params) {
        String text = messageSource.getMessage(msgKey, params, LocaleContextHolder.getLocale());
        redirect.addFlashAttribute(MSG_ATTRIBUTE_NAME, new WebMessage(cssClass, text));
    }

    public record WebMessage(String cssClass, String text) {
    }
}
