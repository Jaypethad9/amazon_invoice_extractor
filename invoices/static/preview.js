function mountPreview(original){
 const image = original.querySelector('img')
 const status = original.querySelector('small')
 const [previous,next] = original.querySelectorAll('button')
 const controller = new AbortController()
 let url
 async function loadPage(page){
   previous.disabled = next.disabled = true
   status.textContent = 'Loading…'
   try {
     const response = await fetch(original.dataset.src + (page ? '?page='+page : ''),
                                  {signal:controller.signal, headers:{Accept:'image/webp, image/png;q=0.8'}})
     if (!response.ok) throw Error()
     const current = Number(response.headers.get('X-Page'))
     const count = Number(response.headers.get('X-Page-Count'))
     const blob = await response.blob()
     if (controller.signal.aborted) return
     if (url) URL.revokeObjectURL(url)
     image.src = url = URL.createObjectURL(blob)
     image.hidden = false
     image.parentElement.scrollTop = 0
     status.textContent = current+' / '+count
     previous.onclick = ()=>loadPage(current-1)
     next.onclick = ()=>loadPage(current+1)
     previous.disabled = current <= 1
     next.disabled = current >= count
   } catch(error) {
     if (!controller.signal.aborted) status.textContent = 'Preview unavailable'
   }
 }
 loadPage()
 return ()=>{
   controller.abort()
   image.hidden = true
   image.removeAttribute('src')
   if (url) URL.revokeObjectURL(url)
 }
}
