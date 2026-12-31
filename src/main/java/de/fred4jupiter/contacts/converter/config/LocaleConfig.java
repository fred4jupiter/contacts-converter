package de.fred4jupiter.contacts.converter.config;

import org.springframework.context.annotation.Bean;
import org.springframework.context.annotation.Configuration;
import org.springframework.web.servlet.LocaleResolver;
import org.springframework.web.servlet.config.annotation.InterceptorRegistry;
import org.springframework.web.servlet.config.annotation.WebMvcConfigurer;
import org.springframework.web.servlet.i18n.AcceptHeaderLocaleResolver;
import org.springframework.web.servlet.i18n.CookieLocaleResolver;
import org.springframework.web.servlet.i18n.LocaleChangeInterceptor;

import java.time.Duration;
import java.util.List;
import java.util.Locale;

/**
 * The language can be selected with the request parameter "lang" on every page and is stored in a cookie. The language of
 * the browser is used until then.
 */
@Configuration
public class LocaleConfig implements WebMvcConfigurer {

    static final String COOKIE_NAME = "language";

    private static final List<Locale> SUPPORTED_LOCALES = List.of(Locale.ENGLISH, Locale.GERMAN);

    @Bean
    public LocaleResolver localeResolver() {
        AcceptHeaderLocaleResolver browserLocaleResolver = new AcceptHeaderLocaleResolver();
        browserLocaleResolver.setSupportedLocales(SUPPORTED_LOCALES);
        browserLocaleResolver.setDefaultLocale(Locale.ENGLISH);

        CookieLocaleResolver localeResolver = new CookieLocaleResolver(COOKIE_NAME);
        localeResolver.setDefaultLocaleFunction(browserLocaleResolver::resolveLocale);
        localeResolver.setCookieMaxAge(Duration.ofDays(365));
        localeResolver.setCookieHttpOnly(true);
        localeResolver.setRejectInvalidCookies(false);
        return localeResolver;
    }

    @Override
    public void addInterceptors(InterceptorRegistry registry) {
        LocaleChangeInterceptor interceptor = new LocaleChangeInterceptor() {
            /**
             * @return null for an unsupported language, this resets the selection to the language of the browser
             */
            @Override
            protected Locale parseLocaleValue(String localeValue) {
                return SUPPORTED_LOCALES.stream()
                    .filter(locale -> locale.getLanguage().equals(localeValue))
                    .findFirst().orElse(null);
            }
        };
        interceptor.setParamName("lang");
        registry.addInterceptor(interceptor);
    }
}
