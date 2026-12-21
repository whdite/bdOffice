package office.bigdog.mobile;

import android.util.Base64;
import java.io.ByteArrayInputStream;
import java.net.URI;
import java.security.KeyStore;
import java.security.cert.CertificateFactory;
import java.security.cert.X509Certificate;
import javax.net.ssl.SSLContext;
import javax.net.ssl.TrustManager;
import javax.net.ssl.TrustManagerFactory;
import javax.net.ssl.X509TrustManager;
import okhttp3.CertificatePinner;
import okhttp3.OkHttpClient;

// Trust is scoped to one QR-selected private IPv4 endpoint and one leaf
// certificate. Never replace platform validation on other hosts or WebSockets.
final class LanNetwork {
    private String address, pin;
    private OkHttpClient local;

    synchronized OkHttpClient client(OkHttpClient platform,String url,String encoded) throws Exception {
        URI uri = new URI(url);
        String ip=uri.getHost();
        if (!"https".equals(uri.getScheme()) || ip==null || uri.getPort()!=48219 ||
            uri.getRawQuery()!=null || uri.getRawFragment()!=null || uri.getUserInfo()!=null ||
            !uri.getRawPath().matches("/mobile/v1/(health|challenge|pair|resume|rpc)") ||
            !ip.matches("(10\\.|192\\.168\\.|172\\.(1[6-9]|2[0-9]|3[01])\\.).*") ||
            !ip.matches("([0-9]{1,3}\\.){3}[0-9]{1,3}") || encoded.length()>1602) throw new IllegalArgumentException();
        for(String piece: ip.split("\\.")) {
            int n=Integer.parseInt(piece);
            if(n>255 || !Integer.toString(n).equals(piece))throw new IllegalArgumentException();
        }
        if(local!=null && ip.equals(address) && encoded.equals(pin))return local;
        byte[] bytes=Base64.decode(encoded,Base64.NO_WRAP);
        X509Certificate leaf=(X509Certificate)CertificateFactory.getInstance("X.509")
            .generateCertificate(new ByteArrayInputStream(bytes));
        leaf.checkValidity();
        if(leaf.getBasicConstraints()>=0)throw new IllegalArgumentException();
        KeyStore keys=KeyStore.getInstance(KeyStore.getDefaultType());
        keys.load(null,null);
        keys.setCertificateEntry("bigdog-office-lan",leaf);
        TrustManagerFactory factory=TrustManagerFactory.getInstance(TrustManagerFactory.getDefaultAlgorithm());
        factory.init(keys);
        TrustManager[] managers=factory.getTrustManagers();
        if(managers.length!=1 || !(managers[0] instanceof X509TrustManager))throw new IllegalStateException();
        X509TrustManager trust=(X509TrustManager)managers[0];
        SSLContext tls=SSLContext.getInstance("TLS");
        tls.init(null,managers,null);
        local=platform.newBuilder().proxy(java.net.Proxy.NO_PROXY)
            .sslSocketFactory(tls.getSocketFactory(),trust)
            .certificatePinner(new CertificatePinner.Builder().add(ip,CertificatePinner.pin(leaf)).build())
            .build();
        address=ip;pin=encoded;
        return local;
    }
}
